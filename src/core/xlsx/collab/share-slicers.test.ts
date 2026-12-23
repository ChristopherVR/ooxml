import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { createEditSession } from '../edit/session';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { keptSlicers } from '../slicer/kept';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type Peer, peer, sync } from './test-support/peers';

const PIVOT_FIELDS = { source: 'Data!A1:C4', rowField: 'Category', valueField: 'Amount' };

/** Two people in a room of a table on the first sheet and a report on the second. */
async function pair(): Promise<[Peer, Peer, string]> {
	const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
	const edit = createEditSession(workbook);
	[
		['Category', 'Amount', 'Day'],
		['Fruit', '10', '2025-01-15'],
		['Veg', '5', '2025-02-10'],
		['Fruit', '7', '2025-03-20'],
	].forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, value)));
	const pivot = edit.createPivotTable(1, { row: 0, col: 0 }, PIVOT_FIELDS);
	edit.createTable(0, { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } }, true);
	const bytes = await saveXlsx(workbook);
	const a = peer(await loadXlsx(bytes), undefined, 1);
	return [a, peer(await loadXlsx(bytes), a, 2), pivot];
}

const tableName = (p: Peer): string => p.edit.workbook.sheets[0]!.tables[0]!.name;
const frames = (workbook: Workbook) =>
	workbook.sheets.map((sheet) =>
		sheet.drawings.flatMap((d) => (d.kind === 'slicer' || d.kind === 'timeline' ? [d] : [])),
	);
/** What everyone must agree on: names, captions, sources and places. */
const shown = ({ edit: { workbook } }: Peer) => ({
	frames: frames(workbook).map((list) =>
		list.map(({ kind, name, anchor }) => [kind, name, anchor]),
	),
	slicers: workbook.slicers?.slicers.map(({ name, cache, caption, style, columnCount }) => [
		name,
		cache,
		caption,
		style,
		columnCount,
	]),
	caches: workbook.slicers?.caches.map(({ name, source, sortOrder }) => [name, source, sortOrder]),
	timelines: workbook.slicers?.timelines.map(({ name, level, caption }) => [name, level, caption]),
	timelineCaches: workbook.slicers?.timelineCaches.map(({ name, pivots, bounds, selection }) => [
		name,
		pivots,
		bounds,
		selection,
	]),
});

function expectAgreed(a: Peer, b: Peer): void {
	expect(shown(b)).toEqual(shown(a));
	expect([...a.errors, ...b.errors]).toEqual([]);
}

interface Entry {
	kind: string;
	name: string;
	anchor: { from: Record<string, unknown> };
	view: Record<string, unknown>;
	cache: Record<string, unknown>;
}

/** One entry of the room, as a peer of another program could write it. */
function tamper(from: Peer, to: Peer, change: (entry: Entry) => void): void {
	const map = from.doc.getMap<unknown>('xlsx:slicers');
	const [key, entry] = [...map.entries()][0]!;
	const next = structuredClone(entry) as { d: Entry };
	change(next.d);
	from.doc.transact(() => map.set(`${key}x`, next), 'other program');
	sync(from, to);
}

describe('sharing slicers and timelines', () => {
	it('carries a slicer that is inserted, moved, restyled and deleted', async () => {
		const [a, b] = await pair();
		const name = a.edit.insertSlicer(0, {
			kind: 'table',
			table: tableName(a),
			column: 'Category',
		});
		sync(a, b);
		expect(frames(b.edit.workbook)[0]).toHaveLength(1);
		expectAgreed(a, b);

		const index = b.edit.workbook.sheets[0]!.drawings.findIndex((d) => d.kind === 'slicer');
		const { anchor } = b.edit.workbook.sheets[0]!.drawings[index]!;
		const moved = { ...anchor, from: { ...anchor.from, row: anchor.from.row + 5 } };
		if (anchor.to) moved.to = { ...anchor.to, row: anchor.to.row + 5 };
		b.edit.setDrawingAnchor(0, index, moved);
		sync(a, b);
		a.edit.updateSlicer(name, { style: 'SlicerStyleDark2', columnCount: 2, caption: 'Kind' });
		sync(a, b);
		expect(frames(a.edit.workbook)[0]![0]!.anchor.from.row).toBe(anchor.from.row + 5);
		expect(a.edit.workbook.slicers!.slicers[0]).toMatchObject({ caption: 'Kind', columnCount: 2 });
		expectAgreed(a, b);

		const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(saved.slicers?.slicers).toHaveLength(1);
		expect(saved.definedNames.map((entry) => entry.name)).toContain(saved.slicers!.caches[0]!.name);

		b.edit.deleteSlicer(name);
		sync(a, b);
		expect(frames(a.edit.workbook).flat()).toEqual([]);
		expect(a.edit.workbook.slicers?.caches ?? []).toEqual([]);
		expectAgreed(a, b);
	});

	it('carries a timeline with the range its report already has', async () => {
		const [a, b, pivot] = await pair();
		a.edit.insertTimeline(1, { pivot, field: 'Day' });
		const cache = a.edit.workbook.slicers!.timelineCaches[0]!.name;
		a.edit.setTimelineSelection(cache, {
			start: '2025-02-01T00:00:00',
			end: '2025-02-28T00:00:00',
		});
		sync(a, b);
		expect(b.edit.workbook.slicers!.timelineCaches[0]).toMatchObject({
			selection: { start: '2025-02-01T00:00:00', end: '2025-02-28T00:00:00' },
		});
		expect(keptSlicers(b.edit.workbook).timelines.size).toBe(1);
		b.edit.updateTimeline(a.edit.workbook.slicers!.timelines[0]!.name, { level: 1 });
		sync(a, b);
		expect(a.edit.workbook.slicers!.timelines[0]!.level).toBe(1);
		expectAgreed(a, b);
		const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(saved.slicers?.timelines).toHaveLength(1);
	});

	it('keeps both slicers of one name that two people insert at once', async () => {
		const [a, b, pivot] = await pair();
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Category' });
		b.edit.insertSlicer(1, { kind: 'pivot', pivot, field: 'Category' });
		sync(a, b);
		const book = a.edit.workbook.slicers!;
		expect(book.slicers).toHaveLength(2);
		expect(new Set(book.slicers.map((slicer) => slicer.name.toLowerCase())).size).toBe(2);
		expect(new Set(book.caches.map((cache) => cache.name.toLowerCase())).size).toBe(2);
		for (const { name } of book.caches)
			expect(a.edit.workbook.definedNames.map((entry) => entry.name)).toContain(name);
		expectAgreed(a, b);
		// The next edit publishes the new names, and nothing changes again.
		a.edit.setCellInput(0, 9, 0, 'x');
		a.edit.updateSlicer(book.slicers[0]!.name, { caption: 'First' });
		sync(a, b);
		expectAgreed(a, b);
	});

	it('follows a report that a co-author renames', async () => {
		const [a, b, pivot] = await pair();
		a.edit.insertSlicer(1, { kind: 'pivot', pivot, field: 'Category' });
		sync(a, b);
		b.edit.updatePivotTable(1, pivot, { name: 'Renamed' });
		sync(a, b);
		expect(a.edit.workbook.slicers!.caches[0]!.source).toMatchObject({
			pivots: [{ name: 'Renamed' }],
		});
		expect(keptSlicers(a.edit.workbook).slicers.size).toBe(1);
		expectAgreed(a, b);
	});

	it('removes a slicer with its table and brings both back on undo', async () => {
		const [a, b] = await pair();
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Category' });
		sync(a, b);
		a.edit.convertTableToRange(0, tableName(a));
		sync(a, b);
		expect(b.edit.workbook.slicers?.slicers ?? []).toEqual([]);
		a.room.undo();
		sync(a, b);
		expect(b.edit.workbook.slicers?.slicers).toHaveLength(1);
		expectAgreed(a, b);
	});

	it('gives someone who joins later the slicers of the room', async () => {
		const [a, , pivot] = await pair();
		a.edit.insertSlicer(1, { kind: 'pivot', pivot, field: 'Category' });
		const c = peer(createWorkbook(), a, 3);
		expect(c.edit.workbook.slicers?.slicers).toHaveLength(1);
		expectAgreed(a, c);
	});

	it('leaves the slicers of each peer alone in a room of an older release', async () => {
		const [a, , pivot] = await pair();
		const old = new Y.Doc();
		Y.applyUpdate(old, Y.encodeStateAsUpdate(a.doc));
		old.getMap('xlsx:meta').delete('slicers');
		const mine = await loadXlsx(await saveXlsx(a.edit.workbook));
		createEditSession(mine).insertSlicer(1, { kind: 'pivot', pivot, field: 'Category' });
		const c = peer(mine, { doc: old } as Peer, 3);
		expect(c.edit.workbook.slicers?.slicers).toHaveLength(1);
	});

	it.each<[string, (entry: Entry) => unknown]>([
		['a name with a control character', (e) => (e.name = 'a\u0001')],
		['a name that is too long', (e) => (e.name = 'a'.repeat(256))],
		['an anchor outside the sheet', (e) => (e.anchor.from.row = 2 ** 40)],
		['an anchor offset that is no number', (e) => (e.anchor.from.colOffset = '1')],
		['a cache name that is no defined name', (e) => (e.cache.name = 'x"/><y')],
		['markup of its own', (e) => (e.view.extLstXml = '<extLst/>')],
		['a part name', (e) => (e.cache.partName = 'xl/workbook.xml')],
		['a setting named like a prototype member', (e) => Object.assign(e.view, { constructor: 1 })],
		['too many columns', (e) => (e.view.columnCount = 1e9)],
		['a table and PivotTables', (e) => (e.cache.pivots = ['a/b'])],
		['no source', (e) => delete e.cache.table],
		['an unknown kind', (e) => (e.kind = 'image')],
	])('refuses an entry with %s', async (_label, change) => {
		const [a, b] = await pair();
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Category' });
		sync(a, b);
		tamper(a, b, change);
		expect(b.edit.workbook.slicers!.slicers).toHaveLength(1);
		expect(b.leftOut).toContain('slicers.entry');
		expect(b.errors).toEqual([]);
	});

	it('leaves out an entry whose source is not in the workbook', async () => {
		const [a, b] = await pair();
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Category' });
		sync(a, b);
		tamper(a, b, (entry) => {
			entry.cache.table = 'nobody/none';
		});
		expect(b.edit.workbook.slicers!.slicers).toHaveLength(1);
		expect(b.errors).toEqual([]);
	});

	it('leaves an entry it does not draw in the room as it is', async () => {
		const [a, b] = await pair();
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Category' });
		sync(a, b);
		tamper(a, b, (entry) => Object.assign(entry.view, { laterSetting: 1 }));
		const map = b.doc.getMap<{ d: Entry }>('xlsx:slicers');
		const later = [...map.keys()].find((key) => key.endsWith('x'))!;
		const orphan = `${later}x`;
		const { i, d } = structuredClone(map.get(later)!) as { i?: number; d: Entry };
		const source = { ...d, name: 'Orphan', view: {}, cache: { ...d.cache, table: 'no/one' } };
		b.doc.transact(() => map.set(orphan, { i, d: source } as never), 'other program');
		sync(a, b);
		const before = [later, orphan].map((key) => structuredClone(map.get(key)));
		// Neither another edit nor new slicers, one of them of that very name, take its place.
		b.edit.updateSlicer('Category', { caption: 'Kind' });
		b.edit.insertSlicer(0, { kind: 'table', table: tableName(b), column: 'Amount' });
		b.edit.insertSlicer(0, { kind: 'table', table: tableName(b), column: 'Day' });
		expect([later, orphan].map((key) => map.get(key))).toEqual(before);
		b.edit.deleteSlicer('Category');
		sync(a, b);
		expect([later, orphan].map((key) => map.get(key))).toEqual(before);
		expect(map.size).toBe(4);
		expect(a.edit.workbook.slicers!.slicers).toHaveLength(2);
		expectAgreed(a, b);
	});
});
