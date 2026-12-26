// Where a connection's data lands: the query tables that use it, the sheet and cell range each one
// fills (a table, or the range a hidden defined name holds) and the properties that steer a refresh.
import { parseRange, type CellRange } from '../address';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { NS, first, elements, parseXml, relAttr } from '../../xml/index';
import type { DefinedName, Table, Workbook } from '../model';
import { SourceIndex } from '../read/source-index';
import { queryRoot, readConnections } from './connections-read';
import { queryFields, type QueryField } from './query-fields';

export type GrowShrink = 'insertDelete' | 'insertClear' | 'overwriteClear';

/** One query table: where it sits and how Excel refills it. */
export interface QueryTarget {
	/** The query table part. */
	part: string;
	name: string;
	connectionId: number;
	sheet: number;
	/** The cells it fills, header row included when it has one. */
	range: CellRange;
	/** The table the query fills, when it loads into one. */
	table?: Table;
	/** Column order in the loaded sheet, including unbound and calculated fields. */
	fields?: readonly QueryField[];
	/** First row is a header row (`headers`, default true). */
	headers: boolean;
	/** Copy formulas of adjacent columns down (`fillFormulas`). */
	fillFormulas: boolean;
	/** Keep the formatting of the first data row for new rows (`preserveFormatting`, default true). */
	preserveFormatting: boolean;
	growShrink: GrowShrink;
	/** `disableRefresh`: Excel refuses to refresh it. */
	disabled: boolean;
}

const flag = (tag: Element, name: string, fallback: boolean): boolean => {
	const value = tag.getAttribute(name);
	return !tag.hasAttribute(name) ? fallback : value === '1' || value === 'true';
};

/** The sheet part of each workbook sheet, by `sheetId`. */
function sheetPartsById(source: SourceIndex, book: string): Map<number, string> {
	const out = new Map<number, string>();
	const xml = source.text(book) ?? '';
	if (!xml) return out;
	const list = first(parseXml(xml).documentElement, 'sheets', NS.x);
	for (const node of list ? elements(list) : []) {
		const id = Number(node.getAttribute('sheetId'));
		const rid = relAttr(node, 'id');
		const rel = rid ? source.rels(book).get(rid) : undefined;
		const part = rel ? source.target(book, rel) : undefined;
		if (part) out.set(id, part);
	}
	return out;
}

/** The query tables of the workbook that use `connectionId` (all of them when omitted). */
export function queryTargets(workbook: Workbook, connectionId?: number): QueryTarget[] {
	return [...savedTargets(workbook, connectionId), ...hostTargets(workbook, connectionId)];
}

/** The tables Get Data filled in this session, which have no query table part yet. */
function hostTargets(workbook: Workbook, connectionId?: number): QueryTarget[] {
	const added = new Map(
		(workbook.dataConnections?.connections ?? []).filter((c) => c.added).map((c) => [c.id, c]),
	);
	if (!added.size) return [];
	return workbook.sheets.flatMap((sheet, index) =>
		sheet.tables.flatMap((table): QueryTarget[] => {
			const connection = table.hostQuery && added.get(table.hostQuery.connectionId);
			if (!connection || (connectionId !== undefined && connection.id !== connectionId)) return [];
			return [
				{
					part: `table:${sheet.sheetId}:${table.id}`,
					name: table.name,
					connectionId: connection.id,
					sheet: index,
					range: table.range,
					table,
					fields: table.columns.map((column) =>
						column.calculatedColumnFormula ? 'calculated' : (column.queryField ?? 'keep'),
					),
					headers: table.headerRow,
					fillFormulas: false,
					preserveFormatting: true,
					growShrink: 'insertDelete',
					disabled: !!connection.deleted,
				},
			];
		}),
	);
}

function savedTargets(workbook: Workbook, connectionId?: number): QueryTarget[] {
	const parts = workbook.source?.parts;
	if (!parts) return [];
	const source = new SourceIndex(parts, workbook.source?.archive);
	const book = source.workbookPart();
	if (!book) return [];
	const byId = sheetPartsById(source, book);
	const disabled = new Set(workbook.dataConnections?.removedIds);
	for (const connection of workbook.dataConnections?.connections ?? readConnections(workbook))
		if (connection.deleted) disabled.add(connection.id);
	const names = queryNames(workbook);
	const out: QueryTarget[] = [];
	for (const [sheetIndex, sheet] of workbook.sheets.entries()) {
		const sheetPart =
			sheet.partName ?? sheet.preserved.get('source:copiedSheet')?.[0] ?? byId.get(sheet.sheetId);
		if (!sheetPart) continue;
		const owned = (rels: PartRels): { part: string; table?: Table }[] =>
			[...rels].flatMap(([owner, ownerPart]) =>
				[...source.rels(owner).values()]
					.filter((rel) => rel.type === RELATIONSHIP_TYPES.queryTable)
					.map((rel) => source.target(owner, rel))
					.filter((part): part is string => !!part)
					.flatMap((part): { part: string; table?: Table }[] => {
						const table = sheet.tables.find((t) => (t.partName ?? t.copiedFrom) === ownerPart);
						// Removing a table must not redirect its refresh into a same-named range.
						return table ? [{ part, table }] : ownerPart ? [] : [{ part }];
					}),
			);
		const owners: PartRels = new Map([[sheetPart, '']]);
		for (const rel of source.rels(sheetPart).values()) {
			const target =
				rel.type === RELATIONSHIP_TYPES.table ? source.target(sheetPart, rel) : undefined;
			if (target) owners.set(target, target);
		}
		for (const { part, table } of owned(owners)) {
			const query = queryRoot(source, part);
			if (!query || (connectionId !== undefined && query.id !== connectionId)) continue;
			const { root: tag, id, name } = query;
			const range = table ? table.range : nameRange(names(sheetIndex, name), sheet.name);
			if (!range) continue;
			const grow = tag.getAttribute('growShrinkType');
			const fields = queryFields(tag, range.end.col - range.start.col + 1, table);
			out.push({
				part,
				name,
				connectionId: id,
				sheet: sheetIndex,
				range,
				...(table ? { table } : {}),
				...(fields ? { fields } : {}),
				headers: table?.headerRow ?? flag(tag, 'headers', true),
				fillFormulas: flag(tag, 'fillFormulas', false),
				preserveFormatting: flag(tag, 'preserveFormatting', true),
				growShrink: grow === 'insertClear' || grow === 'overwriteClear' ? grow : 'insertDelete',
				disabled:
					disabled.has(id) ||
					!fields ||
					flag(tag, 'disableRefresh', false) ||
					(!!grow && !['insertDelete', 'insertClear', 'overwriteClear'].includes(grow)),
			});
		}
	}
	return out;
}

type PartRels = Map<string, string>;

/** Finds the defined name of a query table; built once for all queries of a workbook. */
export type QueryNames = (sheet: number, queryName: string) => DefinedName | undefined;

/** What stays of a query's name in the defined name Excel makes of it. */
const lettersOf = (name: string): string => name.replace(/[^\p{L}\p{N}.\\?]/gu, '').toLowerCase();

/**
 * The names Excel keeps for query tables. They are spelled like the query unless a defined name may
 * not be: Excel 16 gives `my data-1` the name `my_data_1`, `A1` `A1_` and `2024 (x)` `_2024__x`. An
 * ambiguous name is never the target.
 */
export function queryNames({ definedNames }: Workbook): QueryNames {
	const exact = new Map<string, DefinedName | undefined>();
	const alike = new Map<string, DefinedName>();
	const key = (sheet: number | undefined, name: string) => `${sheet ?? ''}!${name}`;
	for (const entry of definedNames) {
		const own = key(entry.localSheet, entry.name.toLowerCase());
		exact.set(own, exact.has(own) ? undefined : entry);
		if (entry.localSheet === undefined) continue;
		const loose = key(entry.localSheet, lettersOf(entry.name));
		if (!alike.has(loose)) alike.set(loose, entry);
	}
	return (sheet, queryName) => {
		const name = queryName.toLowerCase();
		for (const own of [key(sheet, name), key(undefined, name)])
			if (exact.has(own)) return exact.get(own);
		return alike.get(key(sheet, lettersOf(name)));
	};
}

/** The range of the hidden name Excel keeps for a query table (named after the query table). */
export function nameRange(name: DefinedName | undefined, sheetName: string): CellRange | undefined {
	const match = name
		? /^=?(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/i.exec(name.formula)
		: null;
	if (!match) return undefined;
	const refSheet = (match[1] ?? match[2] ?? '').replace(/''/g, "'");
	if (refSheet.toLowerCase() !== sheetName.toLowerCase()) return undefined;
	return parseRange((match[3] ?? '').replace(/\$/g, ''));
}
