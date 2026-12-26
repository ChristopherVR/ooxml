// Keeps query tables in step with the cells they fill. Excel 16 opens a workbook with a query
// table only when its sheet has a defined name spelled like the query and holding exactly the cells
// the provider fills (measured: a missing, workbook-wide or outdated name makes the whole file
// unreadable), and the fields have to list every column of the table. Loaded by a save only when
// the package has query tables.
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { parseRelationships, relationshipsPartFor, resolvePartPath } from '../../opc/index';
import {
	NS,
	buildXml,
	children,
	elements,
	first,
	parseXml,
	type XmlElement,
} from '../../xml/index';
import { formatRange, parseRange, quoteSheetName, type CellRange } from '../address';
import { nameRange, queryNames } from '../links/query-targets';
import type { DefinedName, Workbook } from '../model';
import { boolAttr, numAttr, xAtt } from '../read/xml-util';
import type { PackageWriter } from './package-writer';

type Parts = { type: string; part: string; id: string }[];

function textOf(writer: PackageWriter, part: string): string | undefined {
	const data = writer.peek(part);
	return typeof data === 'object' ? new TextDecoder().decode(data) : data;
}

function targetsOf(writer: PackageWriter, part: string): Parts {
	const xml = textOf(writer, relationshipsPartFor(part));
	if (!xml) return [];
	return [...parseRelationships(xml).values()].flatMap(({ type, id, target, mode }) => {
		if (mode === 'External') return [];
		const path = resolvePartPath(part, target);
		return [{ type, id, part: writer.has(path) ? path : (writer.source?.actual(path) ?? path) }];
	});
}

const setFlag = (node: XmlElement, name: string, off: boolean): void => {
	if (off) node.setAttribute(name, '0');
	else node.removeAttribute(name);
};

/**
 * Gives every column of the table its field, in column order as Excel saves them: a column the
 * provider does not fill is not data bound, and a field whose column is gone is listed as deleted.
 * Returns how many columns before and after those of the provider are the user's own.
 */
function syncFields(table: XmlElement, query: XmlElement): { left: number; right: number } {
	const list = first(table, 'tableColumns', NS.x);
	const columns = list ? children(list, 'tableColumn', NS.x) : [];
	const refresh = first(query, 'queryTableRefresh', NS.x);
	const fields = refresh && first(refresh, 'queryTableFields', NS.x);
	if (!refresh || !fields) return { left: 0, right: 0 };
	const doc = query.ownerDocument;
	const make = (name: string) =>
		doc.createElementNS(NS.x, query.prefix ? `${query.prefix}:${name}` : name);
	const entries = children(fields, 'queryTableField', NS.x);
	const byColumn = new Map(entries.map((node) => [numAttr(node, 'tableColumnId'), node]));
	// Fields that do not name their columns say nothing about a table that was edited.
	if (byColumn.size !== entries.length || byColumn.has(undefined))
		return {
			left: numAttr(refresh, 'unboundColumnsLeft') ?? 0,
			right: numAttr(refresh, 'unboundColumnsRight') ?? 0,
		};
	let next = Math.max(
		numAttr(refresh, 'nextId') ?? 1,
		...entries.map((node) => (numAttr(node, 'id') ?? 0) + 1),
	);
	const ordered = columns.map((column) => {
		const id = numAttr(column, 'id');
		const known = byColumn.get(id);
		byColumn.delete(id);
		const node = known ?? make('queryTableField');
		if (!known) {
			node.setAttribute('id', String(next++));
			node.setAttribute('dataBound', '0');
			node.setAttribute('tableColumnId', String(id));
		}
		const field = node.getAttribute('id') ?? '';
		column.setAttribute('uniqueName', field);
		column.setAttribute('queryTableFieldId', field);
		return node;
	});
	const gone = [...byColumn.values()].filter((node) => boolAttr(node, 'dataBound', true));
	if (gone.length) {
		let deleted = first(refresh, 'queryTableDeletedFields', NS.x);
		if (!deleted) {
			deleted = make('queryTableDeletedFields');
			refresh.insertBefore(deleted, fields.nextSibling);
		}
		for (const node of gone) {
			const entry = make('deletedField');
			entry.setAttribute('name', node.getAttribute('name') ?? '');
			deleted.appendChild(entry);
		}
		deleted.setAttribute('count', String(elements(deleted).length));
	}
	for (const node of [...elements(fields)]) fields.removeChild(node);
	for (const node of ordered) fields.appendChild(node);
	fields.setAttribute('count', String(ordered.length));
	refresh.setAttribute('nextId', String(next));
	const bound = ordered.map((node) => boolAttr(node, 'dataBound', true) !== false);
	// Without a column of the provider nothing says where the query was: it keeps the whole table.
	const left = Math.max(0, bound.indexOf(true));
	const right = bound.includes(true) ? bound.length - 1 - bound.lastIndexOf(true) : 0;
	for (const [name, count] of [
		['unboundColumnsLeft', left],
		['unboundColumnsRight', right],
	] as const)
		if (count) refresh.setAttribute(name, String(count));
		else refresh.removeAttribute(name);
	return { left, right };
}

/** The cells the provider fills: the table without its totals row and the user's outer columns. */
function filledRange(table: XmlElement, left: number, right: number): CellRange | undefined {
	const range = parseRange(table.getAttribute('ref') ?? '');
	if (!range) return undefined;
	const { start, end } = range;
	return {
		start: { row: start.row, col: start.col + left },
		end: { row: end.row - (numAttr(table, 'totalsRowCount') ?? 0), col: end.col - right },
	};
}

const absolute = (range: CellRange): string =>
	formatRange(range).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');

/**
 * Brings the query tables of the written sheets in step with their tables and returns the defined
 * names of the workbook with those the queries need. A query that fills cells of a sheet, not a
 * table, goes when its cells are gone, as in Excel.
 */
export function syncQueryTables(
	writer: PackageWriter,
	workbook: Workbook,
	sheetParts: readonly string[],
): DefinedName[] {
	const names = [...workbook.definedNames];
	const find = queryNames(workbook);
	const places = new Map(names.map((name, i) => [name, i]));
	const spelled = new Set(
		names.map(({ localSheet, name }) => `${localSheet}!${name.toLowerCase()}`),
	);
	/** The next free number of each sheet. */
	const numbers = new Map<number, number>();
	const freeName = (sheet: number): string => {
		let n = numbers.get(sheet) ?? 1;
		while (spelled.has(`${sheet}!externaldata_${n}`)) n++;
		numbers.set(sheet, n + 1);
		return `ExternalData_${n}`;
	};
	/** The place of the query's own name; one of the user that is spelled alike holds something else. */
	const placeOf = (sheet: number, query: string): number | undefined => {
		const name = find(sheet, query);
		const isOwn =
			name?.localSheet === sheet &&
			(nameRange(name, workbook.sheets[sheet]!.name) || name.formula.includes('#REF!'));
		const place = isOwn ? places.get(name) : undefined;
		// Of two queries with one name the first keeps it.
		if (isOwn) places.delete(name);
		return place;
	};
	const syncTable = (sheet: number, tablePart: string, queryPart: string): void => {
		const [tableXml, queryXml] = [textOf(writer, tablePart), textOf(writer, queryPart)];
		if (!tableXml || !queryXml) return;
		const table = parseXml(tableXml, { label: 'XLSX table' });
		const query = parseXml(queryXml, { label: 'XLSX query table' });
		const root = query.documentElement;
		const before = [buildXml(table), buildXml(query)];
		const { left, right } = syncFields(table.documentElement, root);
		const range = filledRange(table.documentElement, left, right);
		if (!range) return;
		const headless = numAttr(table.documentElement, 'headerRowCount') === 0;
		if (headless || boolAttr(root, 'headers') === false) setFlag(root, 'headers', headless);
		const refresh = first(root, 'queryTableRefresh', NS.x);
		if (refresh && (headless || boolAttr(refresh, 'headersInLastRefresh') === false))
			setFlag(refresh, 'headersInLastRefresh', headless);
		const formula = `${quoteSheetName(workbook.sheets[sheet]!.name)}!${absolute(range)}`;
		const at = placeOf(sheet, xAtt(root, 'name') ?? '');
		if (at !== undefined) names[at] = { ...names[at]!, formula };
		else {
			const name = freeName(sheet);
			root.setAttribute('name', name);
			names.push({ name, formula, localSheet: sheet, hidden: true });
		}
		const after = [buildXml(table), buildXml(query)];
		if (after[0] !== before[0]) writer.replace(tablePart, after[0]!);
		if (after[1] !== before[1]) writer.replace(queryPart, after[1]!);
	};
	for (const [sheet, sheetPart] of sheetParts.entries()) {
		for (const { type, part, id } of targetsOf(writer, sheetPart)) {
			if (type === RELATIONSHIP_TYPES.table) {
				const query = targetsOf(writer, part).find(
					(target) => target.type === RELATIONSHIP_TYPES.queryTable,
				);
				if (query) syncTable(sheet, part, query.part);
			} else if (type === RELATIONSHIP_TYPES.queryTable) {
				const xml = textOf(writer, part);
				const query = xml && xAtt(parseXml(xml).documentElement, 'name');
				const title = workbook.sheets[sheet]!.name;
				const known = query ? find(sheet, query) : undefined;
				const range = nameRange(known, title);
				if (!known || !range) writer.unlink(sheetPart, id, part);
				else if (known.localSheet === undefined)
					names.push({
						name: known.name,
						formula: `${quoteSheetName(title)}!${absolute(range)}`,
						localSheet: sheet,
						hidden: true,
					});
			}
		}
	}
	return names;
}
