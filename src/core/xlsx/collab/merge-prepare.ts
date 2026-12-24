// Makes the three versions of a workbook comparable: the same name for a sheet that only one
// version renamed, ids of its own for everything that each version added, and the same part names,
// relationship ids and format indexes for what they share.
import { writeZipIncrementalSync } from '../../opc/zip-archive';
import { isSignaturePart } from '../../opc/signature/detection';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { decodeXmlEntities } from '../../xml/lite-doc';
import { decodeEscapes } from '../read/xml-util';
import { xmlTagAttributes, xmlTagSpans } from '../../xml/tags';
import { rewriteFormulas } from '../edit/shift-formulas';
import { renameSheetInFormula, renameTableInFormula } from '../formula/index';
import type { Workbook } from '../model';
import { pivotChartSource } from '../pivot/chart-binding';
import { loadXlsx } from '../read/load';
import { readZipPackage } from '../read/package';
import { saveXlsx } from '../write/save';
import { alignIds, alignParts } from './merge-align';
import {
	MergePackage,
	patchPart,
	pivotCaches,
	relationshipsXml,
	type Three,
} from './merge-package';
import { alignFormats } from './merge-styles';
import { relationshipsPartFor } from '../../opc/relationships';

/** One version of the workbook, as a model and as the package it was read from. */
export interface MergeVersion {
	book: Workbook;
	own: MergePackage;
}
export type Versions = Three<MergeVersion>;

/** A sheet that both versions renamed, each to another name. */
export interface NameConflict {
	sheetId: string;
	names: Three<string>;
}
export type ChooseName = (conflict: NameConflict) => string;

const pack = ({ parts }: MergePackage) =>
	writeZipIncrementalSync(null, parts, undefined, { level: 0 });

async function open(bytes: Uint8Array): Promise<MergePackage> {
	const own = new MergePackage(new Map((await readZipPackage(bytes)).parts));
	// The calculation chain follows from the formulas; Excel writes a new one.
	const chain = own.source.targetOfType(own.main, RELATIONSHIP_TYPES.calcChain);
	if (chain) {
		const rels = [...own.source.rels(own.main).values()];
		const kept = rels.filter((rel) => rel.type !== RELATIONSHIP_TYPES.calcChain);
		own.set(relationshipsPartFor(own.main), relationshipsXml(kept));
		own.parts.delete(chain);
		own.set('[Content_Types].xml', own.parts.get('[Content_Types].xml')!);
	}
	return own;
}

/** New numbers for the items of `mine` that are not in `base` and have one of `theirs`. */
function renumbered(base: string[], mine: string[], theirs: string[]): Map<string, string> {
	const out = new Map<string, string>();
	let last = Math.max(0, ...[...base, ...mine, ...theirs].map(Number).filter(Number.isFinite));
	for (const id of mine) if (!base.includes(id) && theirs.includes(id)) out.set(id, String(++last));
	return out;
}

/** Both versions give what they add the next free number, so one of them has to take another. */
function separateIds([base, mine, theirs]: Three<MergePackage>): void {
	const ids = (list: { id: string }[]) => list.map(({ id }) => id);
	const sheets = renumbered(ids(base.sheets()), ids(mine.sheets()), ids(theirs.sheets()));
	const tables = renumbered(ids(base.tables()), ids(mine.tables()), ids(theirs.tables()));
	if (!sheets.size && !tables.size) return;
	const tableParts = new Set(mine.tables().map(({ part }) => part));
	patchPart(mine, mine.main, (tag, name, value) =>
		tag === 'sheet' && name === 'sheetId' ? sheets.get(value) : undefined,
	);
	for (const part of [...mine.parts.keys()]) {
		if (tableParts.has(part))
			patchPart(mine, part, (tag, name, value) =>
				tag === 'table' && name === 'id' ? tables.get(value) : undefined,
			);
		else if (
			/(?:slicerCache|timelineCache|namedsheetviews)\+xml$/iu.test(
				mine.source.contentType(part) ?? '',
			)
		)
			patchPart(mine, part, (_tag, name, value) =>
				name === 'tabId' ? sheets.get(value) : name === 'tableId' ? tables.get(value) : undefined,
			);
	}
}

interface Names {
	sheets: Map<string, string>;
	tables: Map<string, string>;
}

const decoded = (text: string) => decodeEscapes(decodeXmlEntities(text) ?? text);

function readNames(own: MergePackage): Names {
	const tables = new Map<string, string>();
	for (const { id, part } of own.tables()) {
		for (const { tag } of xmlTagSpans(own.source.text(part) ?? '')) {
			if (tag.local !== 'table') continue;
			const name = xmlTagAttributes(tag.attributes)?.get('displayName');
			if (id && name) tables.set(id, decoded(name));
			break;
		}
	}
	return {
		sheets: new Map(own.sheets().map(({ id, name }) => [id, decoded(name)])),
		tables,
	};
}

/** The name in `used` or a similar one that is free. */
function freeName(
	name: string,
	used: ReadonlySet<string>,
	numbered: (at: number) => string,
): string {
	let next = name;
	for (let at = 2; used.has(next.toLowerCase()); at++) next = numbered(at);
	return next;
}

/** The name of each sheet, and of each table that mine added, in the merged workbook. */
function commonNames([base, mine, theirs]: Three<Names>, choose: ChooseName) {
	const conflicts: NameConflict[] = [];
	const sheets = new Map<string, string>();
	const later: [string, string][] = [];
	for (const id of new Set([base, theirs, mine].flatMap((own) => [...own.sheets.keys()]))) {
		const [b, l, r] = [base, mine, theirs].map((own) => own.sheets.get(id));
		let name = l === undefined || l === b ? (r ?? l ?? b!) : r === undefined || r === b ? l : r;
		if (b !== undefined && l !== undefined && r !== undefined && l !== b && r !== b && l !== r) {
			const conflict: NameConflict = { sheetId: id, names: [b, l, r] };
			conflicts.push(conflict);
			name = choose(conflict);
		}
		if (l === name && r !== name) later.push([id, name]);
		else sheets.set(id, name);
	}
	const used = () => new Set([...sheets.values()].map((name) => name.toLowerCase()));
	for (const [id, name] of later)
		sheets.set(
			id,
			freeName(name, used(), (at) => `${name.slice(0, 31 - ` (${at})`.length)} (${at})`),
		);
	const taken = new Set([...theirs.tables.values()].map((name) => name.toLowerCase()));
	const tables = new Map<string, string>();
	for (const [id, name] of mine.tables)
		if (!base.tables.has(id) && taken.has(name.toLowerCase()))
			tables.set(
				id,
				freeName(name, taken, (at) => `${name}_${at}`),
			);
	return { sheets, tables, conflicts };
}

/** The workbook with other sheet and table names, everywhere they are written. */
async function renamed(own: MergePackage, names: Names): Promise<MergePackage> {
	const current = readNames(own);
	const changes = [...current.sheets].flatMap(([id, from]) => {
		const to = names.sheets.get(id);
		return to === undefined || to === from ? [] : [{ id: Number(id), from, to }];
	});
	const tables = [...names.tables].flatMap(([id, to]) => {
		const from = current.tables.get(id);
		return from === undefined ? [] : [{ from, to }];
	});
	if (!changes.length && !tables.length) return own;
	const book = await loadXlsx(pack(own));
	// Through names nobody has, since two sheets can have changed theirs with each other.
	const steps = [
		changes.map(({ from }, at) => [from, `zzMergedSheet${at}`] as const),
		changes.map(({ to }, at) => [`zzMergedSheet${at}`, to] as const),
	];
	for (const step of steps)
		rewriteFormulas(book, (formula) =>
			step.reduce((text, [from, to]) => renameSheetInFormula(text, from, to), formula),
		);
	const nextName = (name: string) => changes.find(({ from }) => from === name)?.to ?? name;
	for (const { drawings } of book.sheets)
		for (const chart of drawings) {
			if (chart.kind !== 'chart' || !chart.chartSpace?.pivotSource) continue;
			const binding = pivotChartSource(chart.chartSpace);
			if (binding)
				chart.chartSpace.pivotSource.name = `${binding.prefix}${nextName(binding.sheet)}!${binding.pivot}`;
		}
	for (const sheet of book.sheets)
		sheet.name = changes.find(({ id }) => id === sheet.sheetId)?.to ?? sheet.name;
	for (const { from, to } of tables) {
		rewriteFormulas(book, (formula) => renameTableInFormula(formula, from, to));
		for (const sheet of book.sheets)
			for (const table of sheet.tables)
				if (table.displayName === from) Object.assign(table, { name: to, displayName: to });
	}
	return open(await saveXlsx(book));
}

/** Gives each PivotTable cache the same id in every version that has it, and no two the same. */
function alignCacheIds(versions: Three<MergePackage>): void {
	const ids = new Map<string, string>();
	const used = new Set<string>();
	for (const own of versions) {
		const changed = new Map<string, string>();
		for (const { id, part } of pivotCaches(own)) {
			let next = ids.get(part);
			if (next === undefined) {
				let free = Number(id);
				while (used.has(String(free))) free++;
				next = String(free);
				used.add(next);
				ids.set(part, next);
			}
			if (next !== id) changed.set(id, next);
		}
		if (!changed.size) continue;
		const isTable = (part: string) =>
			/\.pivotTable\+xml$/u.test(own.source.contentType(part) ?? '');
		for (const part of [own.main, ...[...own.parts.keys()].filter(isTable)])
			patchPart(own, part, (tag, name, value) =>
				name === 'cacheId' && (tag === 'pivotCache' || tag === 'pivotTableDefinition')
					? changed.get(value)
					: undefined,
			);
	}
}

/** Reads the three files; `choose` gives the name of a sheet that both versions renamed. */
export async function prepareVersions(
	files: Three<Uint8Array>,
	choose: ChooseName,
): Promise<{ versions: Versions; conflicts: NameConflict[] }> {
	let packages = (await Promise.all(files.map(open))) as unknown as Three<MergePackage>;
	if (packages.some(({ parts }) => [...parts.keys()].some(isSignaturePart)))
		throw new SignedPackageError();
	separateIds(packages);
	const names = packages.map(readNames) as unknown as Three<Names>;
	const { sheets, tables, conflicts } = commonNames(names, choose);
	const none = new Map<string, string>();
	packages = (await Promise.all(
		packages.map((own, at) => renamed(own, { sheets, tables: at === 1 ? tables : none })),
	)) as unknown as Three<MergePackage>;
	packages = alignParts(packages);
	alignIds(packages);
	alignCacheIds(packages);
	alignFormats(packages);
	const versions = await Promise.all(
		packages.map(async (own): Promise<MergeVersion> => ({ own, book: await loadXlsx(pack(own)) })),
	);
	return { versions: versions as unknown as Versions, conflicts };
}

export class SignedPackageError extends Error {}
