// What needs a decision, in the smallest units that are safe. A choice takes one version for every
// entry of a unit; everything else stays combined.
import { MAX_OVERLAPS, type MergeOverlapStep, type OverlapLevel } from '../../text/merge-overlap';
import { type CellRange, formatRange } from '../address';
import { blockOf } from './merge-block';
import { type Bundle, bundlesOf, type MergeContext } from './merge-bundles';
import { snapshotEqual } from '../../collab/merge-values';
import { clustered, rangeOf } from './merge-cluster';
import { parseKey, sheetName } from './merge-entries';
import { arrayAround, changedCells, clashesOf, mergeAround, tableAround } from './merge-geometry';
import { type Claim, Groups, RANK, type Rank } from './merge-groups';
import { isMacroKey, macroClaim } from './merge-macros';
import { contentOf, type Moves } from './merge-moves';
import {
	brokenNames,
	dependents,
	isMissing,
	isRearranged,
	needs,
	refersTo,
	type Removal,
	removals,
	whole,
	wholeId,
} from './merge-needs';
import { ORDER } from './merge-order';
import { PLACE } from './merge-place-names';
import { belongsTo } from './merge-refs';
import { cellStep, placeOf } from './merge-show';
import { isReshaped, tableKeys } from './merge-tables';
import { type Change, isUnknownExtension, issuePath, mergeEntry, valuesAt } from './merge-walk';

export interface Unit {
	keys: string[];
	place: MergeOverlapStep[];
	issues: string[];
}

/** An entry of the workbook itself, or a name of the whole workbook; macros stay apart. */
const isGlobal = (key: string) =>
	(key.startsWith('book/') && !isMacroKey(key)) || key.startsWith('name//');

class UnitBuilder {
	readonly groups = new Groups();
	private readonly bundles: Bundle[];

	constructor(
		private readonly context: MergeContext,
		private readonly moves: Moves,
	) {
		this.bundles = bundlesOf(context);
	}

	private claim(keys: readonly string[], rank: Rank, place: MergeOverlapStep[], issue?: string) {
		const claim: Claim = {
			rank,
			place,
			issue: issue ?? `Concurrent changes overlap at ${issuePath(keys[0]!)}.`,
		};
		return this.groups.claim(keys, claim);
	}

	private place(key: string) {
		return placeOf(this.context.versions, this.context.entries, key);
	}

	/** Decides a sheet with everything in it. */
	sheet(id: string, issue?: string): void {
		const name = sheetName(this.context.versions, id);
		this.claim(
			[whole(id)],
			RANK.sheet,
			[{ kind: 'sheet', name }],
			issue ?? `Concurrent changes overlap in ${name}.`,
		);
	}

	private values(key: string) {
		return valuesAt(this.context.entries, key);
	}

	/** A table with the cells that hold its names and totals, and what refers to it if it changed. */
	private table(key: string, issue?: string): void {
		const keys = tableKeys(this.context, key);
		if (keys.length) this.claim(keys, RANK.range, this.place(key), issue);
	}

	/** One entry that both versions changed. */
	private entry(key: string, issue: string): void {
		const { scope, id, kind } = parseKey(key);
		if (scope !== 'book' && id && isMissing(this.context, id)) return this.sheet(id, issue);
		if (kind === 'tables') return this.table(key, issue);
		if (kind === 'cells') {
			const table = tableAround(this.context, key);
			if (table) {
				this.table(table, issue);
				return;
			}
			const range = arrayAround(this.context, key) ?? mergeAround(this.context, key);
			if (range) {
				this.range(id, range.keys, range.range, issue);
				return;
			}
		}
		if ((kind === 'cells' || kind === 'notes') && this.hasMoved(key, kind)) {
			this.sheet(id, issue);
			return;
		}
		this.claim([key], RANK.entry, this.place(key), issue);
	}

	private range(id: string, keys: readonly string[], range: CellRange, issue?: string): void {
		const step = cellStep('cells', sheetName(this.context.versions, id), formatRange(range));
		this.claim(keys, RANK.range, [step], issue);
	}

	private counts: Map<string, number>[] | undefined;
	/**
	 * Whether a version moved content to or from here without a trace that says which lines moved:
	 * taking one version would lose or double an item then.
	 */
	private hasMoved(key: string, kind: string): boolean {
		const { id } = parseKey(key);
		if (this.moves.blocks.some(({ sheet }) => sheet === id)) return false;
		this.counts ??= this.context.entries.map((entries) => {
			const counts = new Map<string, number>();
			for (const [other, value] of entries) {
				const content = other.startsWith('sheet/') ? contentOf(value) : undefined;
				if (content === undefined) continue;
				const own = `${parseKey(other).kind} ${content}`;
				counts.set(own, (counts.get(own) ?? 0) + 1);
			}
			return counts;
		});
		const [before, ...own] = this.values(key).map(contentOf);
		const count = (version: number, content: string | undefined) =>
			content === undefined ? 0 : (this.counts![version]!.get(`${kind} ${content}`) ?? 0);
		return own.some((content, branch) => {
			if (content === before) return false;
			const used = count(0, content);
			return (
				(before !== undefined && count(branch + 1, before) >= count(0, before)) ||
				(used > 0 && count(branch + 1, content) <= used)
			);
		});
	}

	/** Collects what both versions changed. */
	collect(): void {
		const { context } = this;
		const { changes } = context;
		for (const [key, change] of changes) {
			if (isMacroKey(key)) continue;
			const values = this.values(key);
			if (change === 'both') {
				const result = mergeEntry(key, ...values);
				if ('issue' in result) this.entry(key, result.issue);
				else if (parseKey(key).kind === 'tables' && isReshaped(context, key)) this.table(key);
			} else if (change !== 'same' && isUnknownExtension(key, values)) {
				const { id } = parseKey(key);
				const part = id
					? context.versions.map(({ sheets }) => sheets.get(id)?.sheet.partName).find(Boolean)
					: context.versions[0].own.main;
				this.claim([key], RANK.entry, this.place(key), `Unmapped source XML changed in ${part}.`);
			}
		}
		for (const { keys, isWhole } of this.bundles) {
			if (!isWhole) continue;
			const own = new Set(keys.map((key) => changes.get(key)));
			if (own.has('both') || (own.has('mine') && own.has('theirs')))
				this.claim(keys, RANK.group, this.place(keys[0]!));
		}
		const macros = macroClaim(context);
		if (macros) this.claim(macros.keys, RANK.group, macros.place, macros.issue);
		for (const id of context.sheetIds) this.collectSheet(id);
		for (const moved of this.moves.blocks) {
			const name = sheetName(context.versions, moved.sheet);
			const issue = `One version changed content that the other version moved in ${name}.`;
			const block = blockOf(context, moved);
			if (block) this.claim(block.keys, RANK.lines, block.place, issue);
			else this.sheet(moved.sheet, issue);
		}
		for (const { key, users } of brokenNames(context)) {
			if (parseKey(key).kind === 'tables') this.table(key);
			this.claim([key, ...users], RANK.group, this.place(key));
		}
	}

	/** Clashes within a sheet, and changes to a sheet that the other version removed. */
	private collectSheet(id: string): void {
		const { versions, changes, bySheet, mentions } = this.context;
		const [base, ...others] = versions.map(({ sheets }) => sheets.has(id));
		if (!base) return;
		const removed = others.findIndex((isThere) => !isThere);
		if (removed >= 0) {
			if (others.every((isThere) => !isThere)) return;
			const editor: Change = removed === 0 ? 'theirs' : 'mine';
			const before = versions[0].entries;
			const own = (bySheet.get(id) ?? []).some((key) => {
				const now = versions[2 - removed]!.entries.get(key);
				return !snapshotEqual(before.get(key), now) && !isView(key);
			});
			const isNamed = refersTo(this.context, id);
			const isUsed = [...changes].some(
				([key, change]) =>
					!belongsTo(key, id) &&
					(change === editor || change === 'both') &&
					isNamed(mentions.of(2 - removed, key)),
			);
			if (own || isUsed) this.sheet(id);
			return;
		}
		const clashes = clashesOf(this.context, id);
		if (!clashes) return this.sheet(id);
		for (const { keys, range, table } of clashes)
			if (table) this.table(table);
			else
				this.range(
					id,
					keys.filter((key) => changes.get(key) !== 'same'),
					range,
				);
	}

	private removed: Removal[] | undefined;
	private readonly visited = new Set<string>();
	/** Grows every group to all that has to go with it. */
	settle(): void {
		const { changes, bySheet, sheetIds } = this.context;
		const done = new Set<string>();
		const removed = (this.removed ??= removals(this.context));
		for (let isNew = true; isNew;) {
			isNew = false;
			for (const { keys } of this.groups.all())
				for (const key of keys) {
					if (this.visited.has(key)) continue;
					this.visited.add(key);
					isNew = true;
					this.groups.claim([key, ...needs(this.context, key, removed)]);
				}
			for (const { keys } of this.bundles) {
				const claimed = keys.find((key) => this.groups.has(key));
				if (claimed && this.groups.claim([claimed, ...keys])) isNew = true;
			}
			for (const id of sheetIds) {
				if (done.has(id) || !this.groups.has(whole(id))) continue;
				done.add(id);
				isNew = true;
				const own = (bySheet.get(id) ?? []).filter((key) => changes.get(key) !== 'same');
				this.groups.claim([
					whole(id),
					...own,
					...(isRearranged(this.context, this.moves, id) ? dependents(this.context, id) : []),
				]);
			}
		}
	}

	/** Everything that both versions changed, sheet by sheet, and the workbook. */
	collectWhole(): void {
		const { bySheet, changes } = this.context;
		for (const [id, keys] of bySheet) {
			if (!id) continue;
			const own = new Set(keys.map((key) => changes.get(key)));
			if (own.has('both') || (own.has('mine') && own.has('theirs'))) this.sheet(id);
		}
		this.settle();
		for (const { claims, keys } of this.groups.all()) {
			if (!claims.length || keys.some((key) => wholeId(key) !== undefined)) continue;
			for (const key of keys) {
				const { scope, id } = parseKey(key);
				if (scope !== 'book' && id) this.sheet(id);
			}
		}
		const global = [...changes].filter(([key, change]) => isGlobal(key) && change !== 'same');
		if (this.groups.all().some(({ keys }) => keys.some(isGlobal)))
			this.claim(
				global.map(([key]) => key),
				RANK.settings,
				[{ kind: 'settings' }],
			);
		this.settle();
	}

	/** Joins cells to ranges, and ranges to one per sheet, until a person can go through them. */
	reduce(): void {
		for (const gap of [1, Infinity]) {
			const groups = this.groups.all();
			if (groups.length <= MAX_OVERLAPS) return;
			const cells = new Map<string, string[]>();
			for (const { keys } of groups) {
				const [key] = keys;
				if (keys.length !== 1 || !key) continue;
				const { id, kind } = parseKey(key);
				if (kind === 'cells') cells.set(id, [...(cells.get(id) ?? []), key]);
			}
			for (const [id, keys] of cells)
				for (const part of clustered(changedCells(keys), gap)) {
					if (part.length < 2) continue;
					this.range(
						id,
						part.map(({ key }) => key),
						rangeOf(part),
					);
				}
		}
		if (this.groups.all().length > MAX_OVERLAPS) {
			for (const { keys } of this.groups.all())
				for (const key of keys) {
					const { scope, id } = parseKey(key);
					if (scope !== 'book' && id) this.sheet(id);
				}
			this.settle();
		}
	}

	units(): Unit[] {
		const { versions } = this.context;
		return this.groups
			.all()
			.filter(({ claims }) => claims.length)
			.map(({ keys, claims }) => {
				const best = claims.reduce((a, b) => (b.rank > a.rank ? b : a));
				const sheets = keys.flatMap((key) => wholeId(key) ?? []);
				const macros = keys.some(isMacroKey)
					? [this.context.macros?.place[0] ?? { kind: 'macros' as const }]
					: [];
				const place: MergeOverlapStep[] = sheets.length
					? [
							...macros,
							...sheets.map((id) => ({ kind: 'sheet' as const, name: sheetName(versions, id) })),
							...(claims.some(({ rank }) => rank === RANK.settings) ||
							keys.some((key) => key.startsWith('book/') && !isMacroKey(key))
								? [{ kind: 'settings' as const }]
								: []),
						]
					: [...best.place];
				return {
					keys: keys.filter((key) => wholeId(key) === undefined),
					place,
					issues: [...new Set(claims.map(({ issue }) => issue))],
				};
			});
	}
}

const isView = (key: string) =>
	/\/(?:props\/(?:view|windowViews)|kept\/source:sheetViews)$/u.test(key);
/** The units to choose between at a level; `isOrderOpen` when both versions reordered the sheets. */
export function unitsOf(
	context: MergeContext,
	moves: Moves,
	level: OverlapLevel,
	isOrderOpen: boolean,
): Unit[] {
	const builder = new UnitBuilder(context, moves);
	builder.collect();
	builder.settle();
	if (level !== 'fine') builder.collectWhole();
	builder.reduce();
	const units = builder.units();
	if (isOrderOpen)
		units.push({
			keys: [ORDER],
			place: [{ kind: 'settings', name: PLACE.order }],
			issues: ['Both versions moved sheets to other places.'],
		});
	return units;
}
