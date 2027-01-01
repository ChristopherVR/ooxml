import { parseXml } from '../../xml/index';
import { readAdoRecordset, VISIO_DATA_LIMITS } from '../data-recordsets';
import { linkedRowNames } from '../shape-data-row-names';
import { decoder, fromBase64 } from './package';
import type { PieceEntry } from './pieces';
import { setAttr } from './read-shapes';
import { hashTexts } from './read-util';
import type { TablePart } from './recordset-parts';
import { attrOf, escapeAttr, openOf, scanContainer, unescapeAttr } from './scan';

export interface Rows {
	values: Map<string, string>[];
	columns: Map<string, string>;
	primary: string;
	version: string;
}

export function readRows(part: TablePart, budget: { characters: number }): Rows | undefined {
	const { xml, cache } = part;
	const keys =
		scanContainer(xml, 'DataRecordSet')?.children.filter((s) => s.name === 'PrimaryKey') ?? [];
	if (keys.length > 1) return;
	const key = keys[0];
	const primary = key
		? unescapeAttr(attrOf(xml.slice(key.start, key.openEnd), 'ColumnNameID') ?? '')
		: '';
	const names: string[] = [];
	for (const s of scanContainer(xml, 'DataColumns')?.children ?? []) {
		if (s.name !== 'DataColumn') continue;
		const name = attrOf(xml.slice(s.start, s.openEnd), 'ColumnNameID');
		if (!name || names.length >= VISIO_DATA_LIMITS.maxColumns) return;
		names.push(unescapeAttr(name));
	}
	if (!names.length || (key && !names.includes(primary))) return;
	const ado = readAdoRecordset(
		parseXml(decoder.decode(fromBase64(cache))).documentElement,
		budget,
		() => {},
	);
	if (
		ado.rowIds.some((id, i) => id !== String(i + 1)) ||
		ado.columns.length !== names.length ||
		ado.columns.some((c, i) => c.name !== names[i])
	)
		return;
	return {
		values: ado.rows,
		columns: new Map(linkedRowNames(names).map((name, i) => [name, names[i]!])),
		primary,
		version: hashTexts([cache]),
	};
}

function unique({ values, primary }: Rows) {
	const index = new Map<string, number>();
	values.forEach((row, i) => {
		const key = row.get(primary)?.trim();
		if (key) index.set(key, index.has(key) ? -1 : i);
	});
	return index;
}

/** A position identifies a row only without a primary key. A missing or ambiguous key on
 * either side retires the old identity, even if that value returns on a later refresh. */
export function rowKeys(
	rows: Rows,
	batch: string,
	before?: { rows: Rows; entry: { tokens: string[] } },
) {
	const old = before && unique(before.rows);
	const now = unique(rows);
	return rows.values.map((row, i) => {
		const fresh = batch + '.' + i;
		if (!before || before.rows.primary !== rows.primary) return fresh;
		const key = row.get(rows.primary)?.trim() ?? '';
		const prior = rows.primary ? (now.get(key) === i ? old?.get(key) : undefined) : i;
		return prior === undefined ? fresh : (before.entry.tokens[prior] ?? fresh);
	});
}

export type ShapeCells = Map<string, Map<string, Map<string, PieceEntry>>>;

export interface Assignment {
	properties: unknown;
	rows: Rows | undefined;
	index: number | undefined;
	version: unknown;
	unlinked?: () => void;
}
export type ShapeAssignments = Map<Map<string, PieceEntry>, Assignment[]>;

/** Resolve all the sources of one property together. When a row vanishes a different
 * table may still feed the same property. Otherwise keep the last value unlinked. */
export function updateProperties(cells: Map<string, PieceEntry>, sources: Assignment[]) {
	const stale = new Set<string>();
	for (const { properties, rows, index, version } of sources) {
		if (index !== undefined && rows?.version === version) continue;
		if (!Array.isArray(properties) || properties.length > VISIO_DATA_LIMITS.maxColumns) continue;
		for (const name of properties)
			if (typeof name === 'string' && /^\w{1,64}$/.test(name)) stale.add(name);
	}
	if (!stale.size) return;
	const values = new Map<string, string>();
	for (const { rows, index } of sources) {
		if (!rows || index === undefined) continue;
		for (const [property, column] of rows.columns)
			if (stale.has(property)) values.set(property, rows.values[index]!.get(column) ?? '');
	}
	const set = (path: string, value: string) => {
		const cell = cells.get(path);
		if (!cell?.xml) return;
		const tag = openOf(cell.xml);
		if (attrOf(tag, 'F') !== undefined || attrOf(tag, 'E') !== undefined) return;
		const encoded = escapeAttr(value).replace(/[\r\n\t]/g, (c) => '&#' + c.charCodeAt(0) + ';');
		cells.set(path, { ...cell, xml: setAttr(cell.xml, 'V', encoded) });
		return true;
	};
	const retained = new Set<string>();
	for (const property of stale) {
		const path = 's/Property/r/' + property + '/c/';
		const flag = cells.get(path + 'DataLinked')?.xml;
		if (!flag || attrOf(openOf(flag), 'V') !== '1') continue;
		const value = values.get(property);
		if (value !== undefined) set(path + 'Value', value);
		else if (set(path + 'DataLinked', '0') && cells.has(path + 'Value')) retained.add(property);
	}
	// Another table can still supply some of the same fields.
	if (retained.size)
		for (const { properties, unlinked } of sources) {
			if (
				unlinked &&
				Array.isArray(properties) &&
				properties.length <= VISIO_DATA_LIMITS.maxColumns &&
				properties.some((name) => retained.has(name))
			)
				unlinked();
		}
}
