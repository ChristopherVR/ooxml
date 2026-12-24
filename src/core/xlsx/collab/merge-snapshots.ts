import { sha256 } from '../../digest/sha256';
import {
	unchangedBranch,
	type SnapshotMergeOptions,
	type SnapshotMergeResult,
} from '../../opc/merge-snapshots';
import { type MacroDecision, mergeMacros, withMacrosOf } from '../../opc/merge-macros';
import { macroMergeIssue } from '../../opc/vba-merge';
import { readShownVba } from '../../opc/vba-sign';
import {
	chosenSide,
	describeOverlap,
	type MergeChoices,
	type MergeOverlap,
	type MergeSide,
	offerChoices,
	overlapId,
	type OverlapLevel,
} from '../../text/merge-overlap';
import { copyProjectBindings, requiresMacroCopy } from '../document-modules';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/load';
import { saveXlsx } from '../write/save';
import { rememberProjectSource } from '../vba-source';
import { PackageAssembly, type VersionList } from './merge-assemble';
import { buildWorkbook } from './merge-build';
import type { MergeContext } from './merge-bundles';
import { newProblems } from './merge-checks';
import { type Entries, parseKey, readEntries, type StyleTable } from './merge-entries';
import { restoreStoredResults } from './merge-formulas';
import { movedBlocks, type Moves } from './merge-moves';
import { isOrderOpen, mergeOrder, ORDER } from './merge-order';
import { isMacroKey, MACRO_KEYS, projectVersion } from './merge-macros';
import type { MergePackage, Three } from './merge-package';
import { type NameConflict, prepareVersions, SignedPackageError } from './merge-prepare';
import { PLACE } from './merge-place-names';
import { MentionIndex } from './merge-refs';
import { showEntries } from './merge-show';
import { type Unit, unitsOf } from './merge-units';
import { changedEntries, mergeEntries, type ThreeEntries } from './merge-walk';

const detached = 'The merge would detach Excel macro content.';
const UNREADABLE = 'The XLSX snapshots could not be safely parsed or combined.';
const LEVELS: readonly OverlapLevel[] = ['fine', 'block', 'part'];

/** Whether macros of `changed` have lost what they belong to in `original`. */
function bindingIssue(original: Workbook, changed: Workbook): string | undefined {
	if (requiresMacroCopy(original) || requiresMacroCopy(changed)) return detached;
	copyProjectBindings(original, changed);
	return requiresMacroCopy(changed) ? detached : undefined;
}
/** Even when there are no concurrent edits, unchanged VBA bytes can have lost
 * their host sheet. Check the revision against the original module bindings. */
const checkBindings = async (base: Uint8Array, revision: Uint8Array) =>
	bindingIssue(await loadXlsx(base), await loadXlsx(revision));

/** The three versions made comparable, with everything in which they differ. */
interface Prepared {
	context: MergeContext;
	entries: ThreeEntries;
	versions: VersionList;
	styles: StyleTable;
	moves: Moves;
	isOrderOpen: boolean;
	names: { conflict: NameConflict; overlap: MergeOverlap }[];
	units: Map<OverlapLevel, { unit: Unit; overlap: MergeOverlap }[]>;
}

const nameOverlap = ({ sheetId, names }: NameConflict): MergeOverlap =>
	describeOverlap({
		part: `sheet/${sheetId}/name`,
		path: 'name',
		place: [
			{ kind: 'sheet', name: names[0] },
			{ kind: 'settings', name: PLACE.name },
		],
		content: names.map((text) => ({ text, properties: [] })),
		source: names,
	});

const unresolved = (issues: readonly string[]): SnapshotMergeResult => ({
	status: 'unresolved',
	issues,
});

/** One merge of three files. A choice runs it again, so what the files hold is read once. */
class WorkbookMerge {
	private readonly prepared = new Map<string, Promise<Prepared>>();

	constructor(private readonly files: Three<Uint8Array>) {}

	private decision: Promise<MacroDecision> | undefined;
	/** What the versions have as macros and custom ribbon; a choice for them is that of their unit. */
	private macros(): Promise<MacroDecision> {
		return (this.decision ??= mergeMacros(this.files));
	}

	private prepare(choices: MergeChoices | undefined): Promise<Prepared> {
		// The sides of the sheet names decide how both files are read.
		const known = this.prepared.get(this.nameKey(choices));
		if (known) return known;
		const next = this.read(choices);
		// The names in conflict are the same whatever is chosen, so the key can follow from them.
		return next.then((prepared) => {
			this.conflicts ??= prepared.names.map(({ overlap }) => overlap.id);
			this.prepared.set(this.nameKey(choices), Promise.resolve(prepared));
			return prepared;
		});
	}

	private conflicts: string[] | undefined;
	private nameKey(choices: MergeChoices | undefined): string {
		if (!this.conflicts) return 'unknown';
		return this.conflicts.map((id) => chosenSide(choices, id) ?? 'theirs').join();
	}

	private async read(choices: MergeChoices | undefined): Promise<Prepared> {
		const { versions: read, conflicts } = await prepareVersions(this.files, (conflict) => {
			const side = chosenSide(choices, nameOverlap(conflict).id);
			return conflict.names[side === 'mine' ? 1 : 2];
		});
		const { versions, styles } = readEntries(read);
		const entries = versions.map((own) => own.entries) as unknown as ThreeEntries;
		const changes = changedEntries(entries);
		const bySheet = new Map<string, string[]>();
		for (const key of changes.keys()) {
			const { scope, id } = parseKey(key);
			const sheet = scope === 'book' ? '' : id;
			const list = bySheet.get(sheet);
			if (list) list.push(key);
			else bySheet.set(sheet, [key]);
		}
		const { overlap: macros } = await this.macros();
		const context: MergeContext = {
			versions,
			entries,
			changes,
			bySheet,
			mentions: new MentionIndex(versions),
			sheetIds: [...new Set(versions.flatMap(({ order }) => order))],
			...(macros && { macros }),
		};
		return {
			context,
			entries,
			versions,
			styles,
			moves: movedBlocks(versions),
			isOrderOpen: isOrderOpen(ordersOf(versions)),
			names: conflicts.map((conflict) => ({ conflict, overlap: nameOverlap(conflict) })),
			units: new Map(),
		};
	}

	/** The units of a level with their overlaps. */
	private unitsAt(prepared: Prepared, level: OverlapLevel) {
		const known = prepared.units.get(level);
		if (known) return known;
		const { context, entries, versions, styles, moves } = prepared;
		const units = unitsOf(context, moves, level, prepared.isOrderOpen).map((unit) => {
			const names = (own: (typeof versions)[number]) =>
				own.order.map((id) => own.sheets.get(id)!.sheet.name);
			const isOrder = unit.keys[0] === ORDER;
			const [first] = unit.keys;
			const macros = unit.keys.some(isMacroKey) ? context.macros : undefined;
			if (macros && unit.keys.every(isMacroKey))
				return { unit, overlap: { ...macros, id: overlapId(level, macros.id) } };
			const shown = [macros?.base, macros?.mine, macros?.theirs];
			return {
				unit,
				overlap: describeOverlap({
					part: first ?? '',
					path: `${level} ${unit.keys.length}`,
					place: unit.place,
					content: isOrder
						? versions.map((own) => ({ text: names(own).join(', '), properties: [] }))
						: versions.map((own, at) => {
								const entry = showEntries(own, unit.keys, styles);
								const macro = shown[at];
								if (!macro) return entry;
								return {
									text: [entry?.text, macro.text].filter(Boolean).join('\n'),
									properties: [...(entry?.properties ?? []), ...(macro.details ?? [])],
								};
							}),
					source: isOrder
						? versions.map(names)
						: entries.map((own) => overlapId(...unit.keys.flatMap((key) => [key, own.get(key)]))),
				}),
			};
		});
		prepared.units.set(level, units);
		return units;
	}

	/** Only the smallest level that the choices are for and larger ones: smaller units were refused. */
	async levels(choices: MergeChoices | undefined): Promise<readonly OverlapLevel[]> {
		if (!choices || !Object.keys(choices).length) return LEVELS;
		if (chosenSide(choices, this.document().id)) return ['part'];
		const prepared = await this.prepare(choices);
		const isBlock =
			!this.unitsAt(prepared, 'fine').some(({ overlap }) => chosenSide(choices, overlap.id)) &&
			this.unitsAt(prepared, 'block').some(({ overlap }) => chosenSide(choices, overlap.id));
		return isBlock ? LEVELS.slice(1) : LEVELS;
	}

	private whole: MergeOverlap | undefined;
	/** The whole file, for what no smaller choice settles. */
	private document(): MergeOverlap {
		return (this.whole ??= describeOverlap({
			part: '',
			path: 'document',
			place: [{ kind: 'document' }],
			content: this.files.map(() => ({ text: '', properties: [] })),
			source: this.files.map((bytes) => overlapId(...sha256(bytes))),
		}));
	}

	async run(choices: MergeChoices | undefined, level: OverlapLevel): Promise<SnapshotMergeResult> {
		const [base, mine, theirs] = this.files;
		if (level === 'part') {
			const overlap = this.document();
			const side = chosenSide(choices, overlap.id);
			if (!side)
				return {
					status: 'unresolved',
					issues: ['The changes of both versions cannot be combined.'],
					overlaps: [overlap],
				};
			const bytes = side === 'mine' ? mine : theirs;
			// The version is taken as it is, so its macros are on the sheets that they were saved with.
			const issue =
				(await macroMergeIssue(base, mine, theirs, bytes, undefined, bytes)) ??
				(requiresMacroCopy(await loadXlsx(bytes)) ? detached : undefined);
			return issue ? unresolved([issue]) : { status: 'merged', bytes: Uint8Array.from(bytes) };
		}
		const macros = await this.macros();
		if (macros.issue) return unresolved([macros.issue]);
		const prepared = await this.prepare(choices);
		const { context, entries } = prepared;
		const units = this.unitsAt(prepared, level);
		if (macros.overlap && !units.some(({ unit }) => unit.keys.some(isMacroKey)))
			return unresolved(['The macros of both versions cannot be compared.']);
		const issues: string[] = [];
		const decided = new Map<string, MergeSide>();
		for (const { conflict, overlap } of prepared.names)
			if (!chosenSide(choices, overlap.id))
				issues.push(`Both versions renamed the sheet ${conflict.names[0]}.`);
		for (const { unit, overlap } of units) {
			const side = chosenSide(choices, overlap.id);
			if (side) for (const key of unit.keys) decided.set(key, side);
			else issues.push(...unit.issues);
		}
		if (issues.length)
			return {
				status: 'unresolved',
				issues: [...new Set(issues)],
				overlaps: [...prepared.names, ...units].map(({ overlap }) => overlap),
			};
		const { merged, issues: open } = mergeEntries(entries, context.changes, decided);
		if (open.length) return unresolved(open);
		const [macroSide] = MACRO_KEYS.flatMap((key) => decided.get(key) ?? []);
		return this.write(prepared, merged, decided.get(ORDER), macroSide);
	}

	private async write(
		{ context, versions, styles }: Prepared,
		merged: Entries,
		orderSide: MergeSide | undefined,
		macroSide: MergeSide | undefined,
	): Promise<SnapshotMergeResult> {
		const kept = new Set(
			[...merged.keys()].flatMap((key) => {
				const { scope, id, kind } = parseKey(key);
				return scope === 'sheet' && kind === 'self' ? [id] : [];
			}),
		);
		for (const key of [...merged.keys()]) {
			const { scope, id } = parseKey(key);
			if (scope !== 'book' && id && !kept.has(id)) merged.delete(key);
		}
		const order = mergeOrder(ordersOf(versions), orderSide, kept);
		const workbook = buildWorkbook(versions, merged, order, styles);
		const books = versions.map(({ book }) => book);
		const problems = newProblems(workbook, books);
		if (problems.length) return unresolved(problems);
		const assembly = new PackageAssembly(versions, merged);
		const own = assembly.build(order.map((id, at) => ({ id, name: workbook.sheets[at]!.name })));
		if (assembly.clashes.length) return unresolved(assembly.clashes);
		// A chosen project goes with the sheets of its version, an unchanged one with the first.
		const host = books[macroSide ? projectVersion(context, merged) : 0]!;
		await this.attach(workbook, own, books, host);
		const issues: string[] = [];
		if (workbook.sheets.some(hasFormula)) {
			restoreStoredResults(workbook, books, issues);
			if (issues.length) return unresolved(issues);
			workbook.valuesStale = true;
			workbook.fullCalcOnLoad = true;
		}
		if (requiresMacroCopy(workbook)) return unresolved([detached]);
		const [base, mine, theirs] = this.files;
		const chosen = macroSide && (macroSide === 'mine' ? mine : theirs);
		const source = chosen ?? (await this.macros()).source;
		const saved = await saveXlsx(workbook);
		const bytes = source ? await withMacrosOf(saved, source) : saved;
		const issue = await macroMergeIssue(
			base,
			mine,
			theirs,
			bytes,
			async (_base, result) => bindingIssue(host, await loadXlsx(result)),
			chosen,
		);
		return issue ? unresolved([issue]) : { status: 'merged', bytes };
	}

	/** Connects the model to the package it is saved with. */
	private async attach(
		workbook: Workbook,
		own: MergePackage,
		books: readonly Workbook[],
		host: Workbook,
	) {
		const { parts, source } = own;
		workbook.source = { parts };
		const reserved = new Set(books.flatMap((book) => book.source?.preservedSlicerCacheIds ?? []));
		if (reserved.size) workbook.source.preservedSlicerCacheIds = [...reserved];
		copyProjectBindings(host, workbook);
		// The macros are described from the merged package, whose parts the save writes; and a project
		// is trusted only when the first version, or the chosen one, trusted it too, so a merge never makes
		// runnable what neither side declared.
		const { vba } = await readShownVba(
			{
				mainPart: own.main,
				mainType: source.contentType(own.main),
				declaredTypes: [
					...source.contentTypes.defaults.values(),
					...source.contentTypes.overrides.values(),
				],
				relationships: source.rels(own.main).values(),
				root: source.rels('').values(),
				names: parts.keys(),
			},
			(opc) => opc.mapPackageReader(parts),
			'workbook',
		);
		if (vba) workbook.vba = vba.trusted && host.vba?.trusted ? vba : { ...vba, trusted: false };
		rememberProjectSource(workbook, source);
	}
}

const ordersOf = (versions: VersionList) =>
	versions.map(({ order }) => order) as unknown as Parameters<typeof isOrderOpen>[0];
const hasFormula = ({ rows }: Workbook['sheets'][number]) =>
	[...rows.values()].some((cells) =>
		[...cells.values()].some(({ formula }) => formula !== undefined),
	);

/**
 * Reconciles saved XLSX files entry by entry: cells, rules, names, tables, and drawings, PivotTables
 * and other groups of parts. This is a three-way merge of snapshots, not recovery of missing
 * collaboration operations. Cells are matched by address, so a change to content that the other
 * version moved (inserted, deleted or sorted rows or columns) is never applied to what is at that
 * address now. Everything that needs a decision is in the `overlaps` of the result, in the
 * smallest units that are safe together; pass `choices` for all of them to settle it.
 */
export async function mergeWorkbookSnapshots(
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	{ choices }: SnapshotMergeOptions = {},
): Promise<SnapshotMergeResult> {
	try {
		const existing = await unchangedBranch(base, local, remote, checkBindings);
		// One version alone can have lost its macros, which is a decision like any other.
		if (existing?.status === 'merged') return existing;
		const merge = new WorkbookMerge([base, local, remote]);
		// Damaged macro relationships, another file format, a signed package and a signature left on
		// other code concern the file as a whole.
		const issue =
			(await macroMergeIssue(base, remote, remote, remote, undefined, remote)) ??
			(await macroMergeIssue(base, local, local, local, undefined, local));
		if (issue) return unresolved([issue]);
		return await offerChoices(
			(own, level) => merge.run(own, level).catch(() => unresolved([UNREADABLE])),
			choices,
			await merge.levels(choices),
		);
	} catch (error) {
		return unresolved([
			error instanceof SignedPackageError
				? 'Signed packages require explicit signature handling before merging.'
				: UNREADABLE,
		]);
	}
}
