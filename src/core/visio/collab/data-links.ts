// A row can feed several shapes, but a shape has only one row in each recordset. Keep its
// RowMap under the recordset id and the two stable keys. Keep the complete part as well:
// released writers know only that part. See recordsets.ts for stable table and row identities.
import { linkedRowNames } from '../shape-data-row-names';
import { VISIO_NS } from '../sheet';
import { type Find, element, findIn, findLocal } from './comments';
import type { DrawingKeys } from './keys';
import { decoder, encoder, fromBase64, isRecordsetsPart, toBase64 } from './package';
import type { ResolvedDrawing } from './read';
import { setAttr } from './read-shapes';
import { hashTexts, split } from './read-util';
import { RECORDSETS } from './recordset-parts';
import { attrOf, openOf, scanContainer, unescapeAttr } from './scan';
import { type SharedDrawing, cellEntry, setIfChanged, str } from './schema';
import type { DrawingSnapshot } from './snapshot';

const prefix = (tag: string) => /^<([\w.-]+):/.exec(tag)?.[1];
function sameNamespace(tag: string, parent: string) {
	const name = prefix(tag);
	const explicit = attrOf(tag, name ? 'xmlns:' + name : 'xmlns');
	return explicit ? explicit === VISIO_NS : name === prefix(parent);
}

/** Only direct RowMap children of an existing DataRecordSet belong to this merge. */
function* sets(xml: string) {
	const root = scanContainer(xml, 'DataRecordSets');
	if (!root) return;
	const owner = xml.slice(root.start, root.openEnd);
	for (const span of root.children) {
		if (span.name !== 'DataRecordSet' || span.selfClosing) continue;
		const open = xml.slice(span.start, span.openEnd);
		if (!sameNamespace(open, owner)) continue;
		const id = attrOf(open, 'ID');
		if (!id || !/^\d+$/.test(id)) continue;
		const set = xml.slice(span.start, span.end);
		const rows = [];
		for (const child of scanContainer(set, 'DataRecordSet')?.children ?? []) {
			if (child.name !== 'RowMap') continue;
			const tag = set.slice(child.start, child.openEnd);
			if (!sameNamespace(tag, open)) continue;
			const page = attrOf(tag, 'PageID'),
				shape = attrOf(tag, 'ShapeID');
			if (!page || !shape || !attrOf(tag, 'RowID')) continue;
			rows.push({ start: span.start + child.start, end: span.start + child.end, page, shape });
		}
		yield { id, rows, close: span.closeStart, set };
	}
}

/** An ambiguous or unaddressable part is safer left whole. */
export function links(bytes: Uint8Array | undefined, find: Find): Map<string, string> | undefined {
	const result = new Map<string, string>();
	if (!bytes) return result;
	const xml = decoder.decode(bytes);
	for (const { id, rows } of sets(xml))
		for (const { start, end, page, shape } of rows) {
			const { p, s } = find(page, shape);
			const key = `${id}/${p}/${s}`;
			if (!p || !s || result.has(key)) return undefined;
			result.set(key, xml.slice(start, end));
		}
	return result;
}

export function clearLinks({ rowMaps }: SharedDrawing, path: string): void {
	rowMaps.delete(path);
	for (const key of [...rowMaps.keys()]) if (key.startsWith(path + '|')) rowMaps.delete(key);
}

/** Bring a part from an older writer into the map outside this person's undo history. */
export function prepareLinks(shared: SharedDrawing, read: () => ResolvedDrawing | undefined): void {
	for (const path of shared.parts.keys()) {
		if (!isRecordsetsPart(path)) continue;
		const part = str(shared.parts.get(path));
		if (!part || shared.rowMaps.get(path) === hashTexts([part])) continue;
		const drawing = read();
		if (!drawing) continue;
		const current = links(fromBase64(part), findIn(drawing.pages));
		clearLinks(shared, path);
		if (!current) continue;
		for (const [key, xml] of current) shared.rowMaps.set(path + '|' + key, xml);
		shared.rowMaps.set(path, hashTexts([part]));
	}
}

// A relink keeps the old DataLinked=1, and two rows can even have the same value. Reassert
// those cells with the new assignment so a concurrent unlink or relink wins or loses both.
function relinkCells(
	{ cells }: SharedDrawing,
	pages: DrawingSnapshot['pages'],
	data: Uint8Array,
	changed: Set<string>,
) {
	const targets = new Map<string, Set<string>[]>();
	for (const { id, set } of sets(decoder.decode(data))) {
		const names: string[] = [];
		for (const child of scanContainer(set, 'DataColumns')?.children ?? []) {
			if (child.name !== 'DataColumn') continue;
			const tag = set.slice(child.start, child.openEnd);
			const name = attrOf(tag, 'ColumnNameID') ?? attrOf(tag, 'Name');
			if (name) names.push(unescapeAttr(name));
		}
		const properties = new Set(linkedRowNames(names));
		for (const key of changed) {
			if (!key.startsWith(id + '/')) continue;
			const target = key.slice(id.length + 1);
			targets.set(target, [...(targets.get(target) ?? []), properties]);
		}
	}
	for (const page of pages)
		for (const shape of page.shapes) {
			const target = page.key + '/' + shape.key;
			const properties = targets.get(target);
			if (!properties) continue;
			for (const piece of shape.pieces) {
				const name = /^s\/Property\/r\/([^/]+)\/c\/(?:DataLinked|Value)$/.exec(piece.path)?.[1];
				if (!name || !properties.some((names) => names.has(name))) continue;
				const key = target + '/' + piece.path;
				const cell = cellEntry(cells.get(key));
				if (cell?.xml) cells.set(key, { ...cell, xml: piece.text });
			}
		}
}

/** Diff against what this editor saw, so an unseen edit is never treated as a local removal. */
export function writeLinks(
	shared: SharedDrawing,
	keys: DrawingKeys,
	path: string,
	data: Uint8Array,
	part: string,
	pages: DrawingSnapshot['pages'],
): void {
	const find = findLocal(keys);
	const before = links(keys.recordsets.get(path), find);
	const now = links(data, find);
	if (!before || !now) clearLinks(shared, path);
	if (!now) return;
	const { rowMaps } = shared;
	const relinked = new Set<string>();
	for (const [key, xml] of now) {
		const old = before?.get(key);
		if (rowMaps.has(path) && old === xml) continue;
		setIfChanged(rowMaps, path + '|' + key, xml);
		if (old && attrOf(openOf(old), 'RowID') !== attrOf(openOf(xml), 'RowID')) relinked.add(key);
	}
	if (relinked.size) relinkCells(shared, pages, data, relinked);
	// An explicit unlink competes with a relink exactly like a change to another row.
	for (const key of before?.keys() ?? []) if (!now.has(key)) rowMaps.set(path + '|' + key, '');
	rowMaps.set(path, hashTexts([part]));
}

/** Keep settings, unrecognised XML and untouched row markup in place. */
export function fill(xml: string, bySet: Map<string, Map<string, string>>): string {
	let from = 0,
		out = '';
	for (const { id, rows, close } of sets(xml)) {
		const wanted = bySet.get(id);
		let insert = close;
		for (const { start, end, page, shape } of rows) {
			const target = page + '/' + shape;
			out += xml.slice(from, start) + (wanted?.get(target) ?? '');
			wanted?.delete(target);
			from = insert = end;
		}
		if (wanted?.size) {
			out +=
				xml.slice(from, insert) +
				[...wanted.keys()]
					.sort()
					.map((k) => wanted.get(k))
					.join('');
			from = insert;
		}
	}
	return out + xml.slice(from);
}

export function resolveLinks(
	{ rowMaps }: SharedDrawing,
	parts: Map<string, string>,
	pages: ResolvedDrawing['pages'],
	assignments?: Map<string, string>,
): void {
	const targets = new Map(
		pages.map((p) => [p.key, { id: p.id, shapes: new Map(p.shapes.map((s) => [s.key, s.id])) }]),
	);
	for (const [path, part] of parts) {
		// A release without row maps wrote the part more recently. Respect its unlinks too.
		const current = path === RECORDSETS && assignments;
		if (!isRecordsetsPart(path) || (!current && rowMaps.get(path) !== hashTexts([part]))) continue;
		const bySet = new Map<string, Map<string, string>>();
		for (const [key, value] of current || rowMaps) {
			if (!key.startsWith(path + '|')) continue;
			const [id, p, s] = split(key.slice(path.length + 1), 2) ?? [];
			const page = p && targets.get(p);
			const shape = s && page && page.shapes.get(s);
			if (!id || !page || !shape) continue;
			let row = element(value, 'RowMap');
			const tag = openOf(row);
			if (!attrOf(tag, 'RowID') || !attrOf(tag, 'ShapeID') || !attrOf(tag, 'PageID')) continue;
			if (attrOf(tag, 'PageID') !== page.id) row = setAttr(row, 'PageID', page.id);
			if (attrOf(tag, 'ShapeID') !== shape) row = setAttr(row, 'ShapeID', shape);
			const group = bySet.get(id) ?? new Map<string, string>();
			group.set(page.id + '/' + shape, row);
			bySet.set(id, group);
		}
		const xml = decoder.decode(fromBase64(part));
		const next = fill(xml, bySet);
		if (next !== xml) parts.set(path, toBase64(encoder.encode(next)));
	}
}
