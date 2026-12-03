// Where a connection's data lands: the query tables that use it, the sheet and cell range each one
// fills (a table, or the range a hidden defined name holds) and the properties that steer a refresh.
import { parseRange, type CellRange } from '../address';
import { RELATIONSHIP_TYPES } from '../../opc/index';
import type { Table, Workbook } from '../model';
import { SourceIndex } from '../read/package';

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

const flag = (tag: string, name: string, fallback: boolean): boolean => {
	const value = new RegExp(`\\b${name}="([^"]*)"`).exec(tag)?.[1];
	return value === undefined ? fallback : value === '1' || value === 'true';
};

/** The sheet part of each workbook sheet, by `sheetId`. */
function sheetPartsById(source: SourceIndex, book: string): Map<number, string> {
	const out = new Map<number, string>();
	const xml = source.text(book) ?? '';
	for (const match of xml.matchAll(/<sheet\b[^>]*>/g)) {
		const id = Number(/\bsheetId="(\d+)"/.exec(match[0])?.[1]);
		const rid = /\b\w+:id="([^"]+)"/.exec(match[0])?.[1];
		const rel = rid ? source.rels(book).get(rid) : undefined;
		const part = rel ? source.target(book, rel) : undefined;
		if (part) out.set(id, part);
	}
	return out;
}

/** The query tables of the workbook that use `connectionId` (all of them when omitted). */
export function queryTargets(workbook: Workbook, connectionId?: number): QueryTarget[] {
	const parts = workbook.source?.parts;
	if (!parts) return [];
	const source = new SourceIndex(parts, workbook.source?.archive);
	const book = source.workbookPart();
	if (!book) return [];
	const byId = sheetPartsById(source, book);
	const out: QueryTarget[] = [];
	for (const [sheetIndex, sheet] of workbook.sheets.entries()) {
		const sheetPart = byId.get(sheet.sheetId);
		if (!sheetPart) continue;
		const owned = (rels: PartRels): { part: string; table?: Table }[] =>
			[...rels].flatMap(([owner, ownerPart]) =>
				[...source.rels(owner).values()]
					.filter((rel) => rel.type === RELATIONSHIP_TYPES.queryTable)
					.map((rel) => source.target(owner, rel))
					.filter((part): part is string => !!part)
					.map((part) => {
						const table = sheet.tables.find((t) => t.partName === ownerPart);
						return table ? { part, table } : { part };
					}),
			);
		const owners: PartRels = new Map([[sheetPart, '']]);
		for (const rel of source.rels(sheetPart).values()) {
			const target =
				rel.type === RELATIONSHIP_TYPES.table ? source.target(sheetPart, rel) : undefined;
			if (target) owners.set(target, target);
		}
		for (const { part, table } of owned(owners)) {
			const tag = /<(?:\w+:)?queryTable\b[^>]*>/.exec(source.text(part) ?? '')?.[0] ?? '';
			const id = Number(/\bconnectionId="(\d+)"/.exec(tag)?.[1]);
			if (!Number.isInteger(id) || (connectionId !== undefined && id !== connectionId)) continue;
			const name = /\bname="([^"]*)"/.exec(tag)?.[1] ?? part;
			const range = table ? table.range : nameRange(workbook, sheetIndex, name, sheet.name);
			if (!range) continue;
			const grow = /\bgrowShrinkType="([^"]*)"/.exec(tag)?.[1] as GrowShrink | undefined;
			out.push({
				part,
				name,
				connectionId: id,
				sheet: sheetIndex,
				range,
				...(table ? { table } : {}),
				headers: flag(tag, 'headers', true),
				fillFormulas: flag(tag, 'fillFormulas', false),
				preserveFormatting: flag(tag, 'preserveFormatting', true),
				growShrink: grow ?? 'insertDelete',
				disabled: flag(tag, 'disableRefresh', false),
			});
		}
	}
	return out;
}

type PartRels = Map<string, string>;

/** The range of the hidden name Excel keeps for a query table (`name` or `ExternalData_n`). */
function nameRange(
	workbook: Workbook,
	sheet: number,
	queryName: string,
	sheetName: string,
): CellRange | undefined {
	const names = workbook.definedNames.filter(
		(n) => n.localSheet === sheet || n.localSheet === undefined,
	);
	const wanted = names.find((n) => n.name.toLowerCase() === queryName.toLowerCase());
	const candidate = wanted ?? names.find((n) => /^ExternalData_\d+$/i.test(n.name));
	const match = candidate
		? /^(?:'((?:[^']|'')+)'|([^'!]+))!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.exec(
				candidate.formula,
			)
		: null;
	if (!match) return undefined;
	const refSheet = (match[1] ?? match[2] ?? '').replace(/''/g, "'");
	if (refSheet.toLowerCase() !== sheetName.toLowerCase()) return undefined;
	return parseRange((match[3] ?? '').replace(/\$/g, ''));
}
