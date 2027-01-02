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

const onReport = { name: 'Slicer_X', field: 'Category', id: 1 };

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
		['a name with a character XML cannot carry', (e) => (e.name = 'a\ufffe')],
		['a name that is too long', (e) => (e.name = 'a'.repeat(256))],
		['an anchor outside the sheet', (e) => (e.anchor.from.row = 2 ** 40)],
		['an anchor offset that is no number', (e) => (e.anchor.from.colOffset = '1')],
		['a cache name that is no defined name', (e) => (e.cache.name = 'x"/><y')],
		['a cache name that reads as a cell', (e) => (e.cache.name = 'A1')],
		['a cache name that reads as a cell of the other style', (e) => (e.cache.name = 'r1c1')],
		['a cache name XML cannot carry', (e) => (e.cache.name = 'a\uffff')],
		['markup of its own', (e) => (e.view.extLstXml = '<extLst/>')],
		['a part name', (e) => (e.cache.partName = 'xl/workbook.xml')],
		['a setting named like a prototype member', (e) => Object.assign(e.view, { constructor: 1 })],
		['too many columns', (e) => (e.view.columnCount = 1e9)],
		['a table and PivotTables', (e) => (e.cache.pivots = ['a/b'])],
		['no source', (e) => delete e.cache.table],
		['a PivotTable left empty', (e) => (e.cache = { ...onReport, pivots: new Array(1) })],
		['a PivotTable that is no text', (e) => (e.cache = { ...onReport, pivots: [null] })],
		['no PivotTable', (e) => (e.cache = { ...onReport, pivots: [] })],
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

	it('refuses an entry with a name with half of a character', async () => {
		const [a, b] = await pair();
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Category' });
		sync(a, b);
		const map = a.doc.getMap<{ d: Entry }>('xlsx:slicers');
		const [key, entry] = [...map.entries()][0]!;
		const next = structuredClone(entry);
		next.d.name = 'a\ud83d';
		a.doc.transact(() => {
			map.set(`${key}x`, next);
			// Text travels as UTF-8, which has no half characters. The older form of a value is JSON,
			// whose escapes do: a program can send one that way.
			map._map.get(`${key}x`)!.content = new Y.ContentJSON([next]);
		}, 'other program');
		sync(a, b);
		expect(b.doc.getMap<{ d: Entry }>('xlsx:slicers').get(`${key}x`)?.d.name).toBe('a\ud83d');
		expect(b.edit.workbook.slicers!.slicers).toHaveLength(1);
		expect(b.leftOut).toContain('slicers.entry');
		expect(b.errors).toEqual([]);
	});

	it.each([
		[1, 2],
		[2, 1],
	])(
		'keeps the slicer of a report that is not shared beside one of its name (%i, %i)',
		async (first, second) => {
			const [{ edit }, , pivot] = await pair();
			const bytes = await saveXlsx(edit.workbook);
			const mine = await loadXlsx(bytes);
			const own = createEditSession(mine);
			// A date filter and a timeline range on one field: such a report stays with its peer.
			const other = own.createPivotTable(1, { row: 0, col: 8 }, PIVOT_FIELDS);
			own.insertSlicer(1, { kind: 'pivot', pivot: other, field: 'Category' });
			const report = mine.sheets[1]!.pivotTables!.find(({ name }) => name === other)!;
			report.dateFilter = { field: 'Category', start: 45_000, end: 45_100 };
			report.condition = { kind: 'dateOlderThan', value: 45_050 };
			const a = peer(mine, undefined, first);
			expect(a.doc.getMap('xlsx:slicers').size).toBe(0);
			const b = peer(await loadXlsx(bytes), a, second);
			const name = b.edit.insertSlicer(1, { kind: 'pivot', pivot, field: 'Category' });
			sync(a, b);
			const { slicers = [], caches = [] } = a.edit.workbook.slicers!;
			expect(slicers).toHaveLength(2);
			expect(new Set(slicers.map((slicer) => slicer.name)).size).toBe(2);
			const reportOf = (slicer: string) => {
				const { cache } = slicers.find((view) => view.name === slicer)!;
				const { source } = caches.find((entry) => entry.name === cache)!;
				return source.kind === 'pivot' ? source.pivots.map((ref) => ref.name) : [];
			};
			expect(reportOf(name)).toEqual([pivot]);
			expect(reportOf(slicers.find((slicer) => slicer.name !== name)!.name)).toEqual([other]);
			expect(frames(a.edit.workbook)[1]).toHaveLength(2);
			expect(b.edit.workbook.slicers!.slicers.map((slicer) => slicer.name)).toEqual([name]);
			// Nothing of it reaches the room later either.
			a.edit.setCellInput(0, 9, 0, 'typed');
			sync(a, b);
			expect(b.edit.workbook.slicers!.slicers).toHaveLength(1);
			expect([...a.errors, ...b.errors]).toEqual([]);
		},
	);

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

	it('draws as many as a workbook can share, each with its own name and id', async () => {
		const [a, b] = await pair();
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Category' });
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Amount' });
		sync(a, b);
		const map = a.doc.getMap<{ i: number; d: Entry }>('xlsx:slicers');
		const entries = [...map.entries()];
		const sheets = [...a.doc.getMap('xlsx:sheets').keys()];
		const long = `${'n'.repeat(239)}\u{1f600}`;
		a.doc.transact(() => {
			for (let n = 0; n < 1500; n++) {
				const [, { d }] = entries[n % 2]!;
				const name = n < 4 ? long : 'S';
				map.set(`${sheets[n % 3 ? 0 : 1]}/copy${n}`, {
					i: n + 10,
					d: { ...d, name, cache: { ...d.cache, name: 'A' } },
				});
			}
		}, 'other program');
		sync(a, b);
		const { slicers, caches } = b.edit.workbook.slicers!;
		expect(slicers).toHaveLength(1024);
		expect(new Set(slicers.map(({ name }) => name.toLowerCase())).size).toBe(1024);
		expect(slicers.map(({ name }) => name)).toContain(`${'n'.repeat(239)} 1`);
		// Two sources, so two caches: the number would make the second one the cell A1.
		expect(caches.map(({ name }) => name).sort()).toEqual([
			'A',
			'A_1',
			'Slicer_Amount',
			'Slicer_Category',
		]);
		const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
		for (const list of frames(saved)) {
			const ids = list.map((frame) => /cNvPr id="(\d+)"/.exec(frame.sourceXml)?.[1]);
			expect(ids).not.toContain(undefined);
			expect(new Set(ids).size).toBe(list.length);
		}
		expect(b.leftOut).toContain('slicers.entry');
		// What this peer does not draw stays in the room when it changes something.
		b.edit.updateSlicer('Category', { caption: 'Kind' });
		expect(b.doc.getMap('xlsx:slicers').size).toBe(1502);
		expect([...a.errors, ...b.errors]).toEqual([]);
	});

	it('leaves the slicers a full room has no place for with their peer', async () => {
		const [a, b] = await pair();
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Category' });
		const map = a.doc.getMap<{ i: number; d: Entry }>('xlsx:slicers');
		const [key, { d }] = [...map.entries()][0]!;
		a.doc.transact(() => {
			for (let n = 1; n < 1024; n++) map.set(`${key}${n}`, { i: n, d: { ...d, name: `S${n}` } });
		}, 'other program');
		a.edit.insertSlicer(0, { kind: 'table', table: tableName(a), column: 'Day' });
		expect(map.size).toBe(1024);
		sync(a, b);
		b.edit.updateSlicer('S5', { caption: 'Five' });
		sync(a, b);
		expect(a.edit.workbook.slicers!.slicers).toHaveLength(1025);
		expect(b.edit.workbook.slicers!.slicers).toHaveLength(1024);
		expect([...a.errors, ...b.errors]).toEqual([]);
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
