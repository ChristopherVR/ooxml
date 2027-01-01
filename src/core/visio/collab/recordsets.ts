// The whole parts and numeric RowMaps remain readable by released editors. Current editors
// additionally publish each definition together with its ADO cache, and address assignments
// by table/page/shape key. A refresh can then move a row without editing the assignment.
import { VISIO_DATA_LIMITS } from '../data-recordsets';
import { element, findLocal, findIn } from './comments';
import { fill, links } from './data-links';
import { DrawingKeys } from './keys';
import type { ResolvedDrawing } from './read';
import { decoder, fromBase64 } from './package';
import { type Fixup, assignIds, fixedId, renumRecord } from './read-ids';
import { setAttr } from './read-shapes';
import { hashTexts, split } from './read-util';
import { RECORDSETS, type TablePart, rebuildTables, tableId, tableParts } from './recordset-parts';
import {
	type Rows,
	type ShapeCells,
	type ShapeAssignments,
	readRows,
	rowKeys,
	updateProperties,
} from './recordset-rows';
import { attrOf, openOf } from './scan';
import {
	type RenumEntry,
	type SharedDrawing,
	isRecord,
	sameRecord,
	setIfChanged,
	str,
} from './schema';

export { clearLinks, prepareLinks, resolveLinks, writeLinks } from './data-links';

interface Entry extends TablePart {
	tokens: string[];
}
interface Table {
	key: string;
	entry: Entry;
	rows: Rows;
}
export type Tables = Map<string, Table>;
export type PendingConflicts = Map<object, { recordsetId: string; page: string; shape: string }>;
export interface DataLinkConflict {
	recordsetId: string;
	pageId: string;
	shapeId: string;
}

/** A Y.Map returns the same assignment until that link is changed. Report each
 * once, with the final page and shape numbers of the drawing the editor accepted. */
export function reportConflicts(
	drawing: ResolvedDrawing,
	seen: WeakSet<object>,
	notify: (links: readonly DataLinkConflict[]) => void,
) {
	if (!drawing.unlinked?.size) return;
	const ids = new Map(
		drawing.pages.map((p) => [
			p.key,
			{ id: p.id, shapes: new Map(p.shapes.map((s) => [s.key, s.id])) },
		]),
	);
	const added: DataLinkConflict[] = [];
	for (const [assignment, { recordsetId, page, shape }] of drawing.unlinked) {
		if (seen.has(assignment)) continue;
		const p = ids.get(page);
		const shapeId = p?.shapes.get(shape);
		if (!p || !shapeId) continue;
		seen.add(assignment);
		added.push({ recordsetId, pageId: p.id, shapeId });
	}
	if (added.length) notify(added);
}

function capture(keys: DrawingKeys, parts: Map<string, Uint8Array>) {
	const data = parts.get(RECORDSETS);
	const tables: Tables = new Map();
	if (!data) return tables;
	const entries = tableParts(fill(decoder.decode(data), new Map()), parts);
	if (!entries) return;
	const budget = { characters: 0 };
	for (const [id, part] of entries) {
		const before = keys.tables.get(id);
		const key = before?.key ?? (keys.seeding ? 's' + id : keys.mint());
		const rows = readRows(part, budget);
		if (!rows) return;
		const tokens =
			before && before.entry.cache === part.cache && before.rows.primary === rows.primary
				? before.entry.tokens
				: rowKeys(rows, keys.seeding ? key : keys.mint(), before);
		tables.set(id, { key, entry: { ...part, tokens }, rows });
	}
	return tables;
}

const rowNumber = (xml: string) => Number(attrOf(openOf(xml), 'RowID')) - 1;

/** Initialise a room from a release without table keys, outside local undo history. */
export function prepareTables(shared: SharedDrawing, drawing: ResolvedDrawing) {
	if (shared.recordsets.size || !drawing.parts.has(RECORDSETS)) return;
	const keys = new DrawingKeys('seed');
	keys.seeding = true;
	const parts = new Map<string, Uint8Array>();
	for (const [path, value] of drawing.parts)
		if (path.startsWith('visio/data/')) parts.set(path, fromBase64(value));
	writeTables(shared, keys, parts, parts.keys(), findIn(drawing.pages));
	if (keys.tables.size) drawing.tables = keys.tables;
}

export function writeTables(
	shared: SharedDrawing,
	keys: DrawingKeys,
	parts: Map<string, Uint8Array>,
	changed: Iterable<string>,
	find = findLocal(keys),
) {
	const { recordsets } = shared;
	const old = keys.recordsets.get(RECORDSETS);
	const data = parts.get(RECORDSETS);
	if (!data && !old) return;
	// Keep an unsupported package or an older room on the numeric RowMap path.
	if (old && !keys.tables.size) return;
	const before = links(old, find);
	const now = links(data, find);
	let tables: Tables | undefined;
	try {
		tables = capture(keys, parts);
	} catch {
		// Unsupported ADO fragments remain intact in the original package.
	}
	if (!before || !now || !tables) {
		keys.tables = new Map();
		if (recordsets.size) recordsets.set('/' + RECORDSETS, false);
		return;
	}
	for (const [id, { key, entry }] of tables) {
		if (!sameRecord(entry, keys.tables.get(id)?.entry)) setIfChanged(recordsets, key, entry);
	}
	for (const [key, xml] of now) {
		const id = key.slice(0, key.indexOf('/'));
		const table = tables.get(id);
		if (!table) continue;
		const old = before.get(key);
		const token = table.entry.tokens[rowNumber(xml)];
		if (!token) continue;
		if (
			old &&
			keys.tables.get(id)?.entry.tokens[rowNumber(old)] === token &&
			setAttr(old, 'RowID', String(rowNumber(xml) + 1)) === xml
		)
			continue;
		setIfChanged(recordsets, table.key + key.slice(id.length), {
			xml,
			token,
			version: table.rows.version,
			properties: [...table.rows.columns.keys()],
		});
	}
	for (const key of before.keys()) {
		if (now.has(key)) continue;
		const id = key.slice(0, key.indexOf('/'));
		const table = keys.tables.get(id);
		if (table) recordsets.set(table.key + key.slice(id.length), '');
	}
	for (const [id, table] of keys.tables) if (!tables.has(id)) recordsets.delete(table.key);
	keys.tables = tables;
	// A refresh in the same second can change just the cache. Stamp exactly the
	// parts this writer replaced. An older writer's edits must take precedence.
	for (const path of changed) {
		const raw = str(shared.parts.get(path));
		if (raw === undefined) recordsets.delete('/' + path);
		else recordsets.set('/' + path, hashTexts([raw]));
	}
}

function sharedTable(key: string, value: unknown, budget: { characters: number; bytes: number }) {
	if (!isRecord(value)) return;
	const cache = str(value.cache);
	const name = str(value.name);
	const tokens = value.tokens;
	if (
		!cache ||
		!name ||
		!Array.isArray(tokens) ||
		tokens.length > VISIO_DATA_LIMITS.maxRows ||
		!tokens.every((t) => typeof t === 'string' && t.length > 0 && t.length <= 128) ||
		new Set(tokens).size !== tokens.length
	)
		return;
	budget.bytes +=
		cache.length + (str(value.xml)?.length ?? 0) + (str(value.connection)?.length ?? 0);
	if (budget.bytes > 64 * 1024 * 1024)
		throw new Error('The shared recordsets exceed the size limit.');
	const xml = element(value.xml, 'DataRecordSet');
	const connection = element(value.connection, 'DataConnection');
	const entry = { cache, name, xml, connection, tokens };
	const id = tableId(entry);
	if (!id) return;
	const rows = readRows(entry, budget);
	if (rows && rows.values.length === tokens.length) return { key, id, rows, entry };
}

export function resolveTables(
	{ recordsets }: SharedDrawing,
	parts: Map<string, string>,
	cells: ShapeCells,
	renum: Map<string, RenumEntry>,
	fixups: Fixup[],
) {
	for (const [key, stamp] of recordsets) {
		if (!key.startsWith('/visio/data/')) continue;
		const data = parts.get(key.slice(1));
		if (data === undefined || stamp !== hashTexts([data])) return;
	}
	if (parts.has(RECORDSETS) && !recordsets.has('/' + RECORDSETS)) return;
	const budget = { characters: 0, bytes: 0 };
	const items = [];
	for (const [key, value] of recordsets) {
		if (!key || key.includes('/')) continue;
		if (items.length >= VISIO_DATA_LIMITS.maxRecordsets)
			throw new Error('Too many shared recordsets.');
		const table = sharedTable(key, value, budget);
		if (!table) return;
		items.push({ ...table, fixed: fixedId(renum, 'd~' + key, table.id) });
	}
	if (!items.length) parts.delete(RECORDSETS);
	const { ids, fresh, claims } = assignIds(items);
	const tables: Tables = new Map();
	const byKey = new Map<string, { id: string; rows: Rows; index: Map<string, number> }>();
	for (const item of items.sort((a, b) => Number(ids.get(a.key)) - Number(ids.get(b.key)))) {
		const { key, entry, rows } = item;
		const id = ids.get(key)!;
		if (id.length > 9) throw new Error('No available recordset number.');
		const value = renumRecord(renum, 'd~' + key, item, fresh.get(key), claims.has(key));
		if (value) fixups.push({ map: 'renum', key: 'd~' + key, value });
		tables.set(id, { key, entry, rows });
		byKey.set(key, { id, rows, index: new Map(entry.tokens.map((token, i) => [token, i])) });
	}
	if (tables.size) rebuildTables(parts, tables);
	const assignments = new Map<string, string>();
	const counts = new Map<string, number>();
	const byShape: ShapeAssignments = new Map();
	const unlinked: PendingConflicts = new Map();
	// Different peers receive these in different orders. Two tables may use a
	// property of the same name on the same shape, so always visit them alike.
	for (const key of [...recordsets.keys()].sort()) {
		const value = recordsets.get(key);
		const [target, p, s] = split(key, 2) ?? [];
		if (!target || !p || !s || !isRecord(value)) continue;
		const table = byKey.get(target);
		const shape = cells.get(p)?.get(s);
		const count = (counts.get(target) ?? 0) + 1;
		if (count > VISIO_DATA_LIMITS.maxRows * 4) throw new Error('Too many shared row assignments.');
		counts.set(target, count);
		const xml = element(value.xml, 'RowMap');
		const token = str(value.token);
		if (!xml || !token || !attrOf(openOf(xml), 'RowID')) continue;
		const index = table?.index.get(token);
		if (shape) {
			const sources = byShape.get(shape) ?? [];
			sources.push({
				properties: value.properties,
				rows: table?.rows,
				index,
				version: value.version,
				...(table?.rows.primary &&
					index === undefined &&
					typeof value.version === 'string' &&
					table.rows.version !== value.version && {
						unlinked: () => unlinked.set(value, { recordsetId: table.id, page: p, shape: s }),
					}),
			});
			byShape.set(shape, sources);
		}
		if (table && index !== undefined)
			assignments.set(
				RECORDSETS + '|' + table.id + '/' + p + '/' + s,
				setAttr(xml, 'RowID', String(index + 1)),
			);
	}
	for (const [shape, sources] of byShape) updateProperties(shape, sources);
	return { tables, links: assignments, unlinked };
}
