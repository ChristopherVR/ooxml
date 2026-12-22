import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { formatRange, parseRange } from '../address';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { readSharedWorkbook } from './adapter';
import { XLSX_EDIT_ORIGIN } from './bind';
import { childMap, sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

function pair(): [Peer, Peer] {
	const a = peer(createWorkbook({ sheets: ['Sheet1'] }));
	a.edit.setRangeValues(0, { row: 0, col: 0 }, [
		['Kind', 'Amount'],
		['keep', 30],
		['drop', 20],
		['keep', 10],
	]);
	a.edit.setAutoFilter(0, parseRange('A1:B4')!);
	return [a, peer(createWorkbook(), a)];
}

const sheet = (p: Peer) => p.edit.workbook.sheets[0]!;
const hidden = (p: Peer) =>
	[...sheet(p).rowInfo].filter(([, info]) => info.hidden).map(([row]) => row);
const column = (p: Peer, col: number) =>
	[1, 2, 3].map((row) => sheet(p).rows.get(row)?.get(col)?.value);
/** A view with `Kind` filtered to "keep", kept in the list with Default unfiltered. */
function keepView(p: Peer): string {
	p.edit.setFilterCriteria(0, 0, { values: ['keep'] });
	const id = p.edit.saveNamedSheetView(0, 'Keep');
	p.edit.setFilterCriteria(0, 0, undefined);
	return id;
}

const viewNames = (p: Peer) => (sheet(p).namedSheetViews ?? []).map((view) => view.name);
const cellsOf = (p: Peer): Y.Map<unknown> => {
	const { sheets } = sharedWorkbook(p.doc);
	return childMap(childMap(sheets, [...sheets.keys()][0]!)!, 'cells')!;
};
/** How many steps `act` adds to what the peer can undo. */
function undoSteps(p: Peer, act: () => void): number {
	let steps = 0;
	const count = ({ origin, changed }: Y.Transaction) => {
		if (origin === XLSX_EDIT_ORIGIN && changed.size) steps++;
	};
	p.doc.on('afterTransaction', count);
	act();
	p.doc.off('afterTransaction', count);
	return steps;
}

function tablePair(): [Peer, Peer] {
	const a = peer(createWorkbook({ sheets: ['Sheet1'] }), undefined, 1);
	a.edit.setRangeValues(0, { row: 0, col: 0 }, [
		['Kind', 'Amount'],
		['keep', 30],
		['drop', 20],
	]);
	a.edit.createTable(0, parseRange('A1:B3')!, true);
	return [a, peer(createWorkbook(), a, 2)];
}

/** A view id (they are GUIDs), different for each `n`. */
const guid = (n: number) =>
	`{00000000-0000-4000-8000-${n.toString(16).toUpperCase().padStart(12, '0')}}`;

describe('sheet views in a shared workbook', () => {
	it('shares the list of views but not which one is shown', () => {
		const [a, b] = pair();
		const id = keepView(a);
		sync(a, b);
		expect(sheet(b).namedSheetViews?.map((view) => view.name)).toEqual(['Keep']);
		a.edit.showNamedSheetView(0, id);
		sync(a, b);
		expect(hidden(a)).toEqual([2]);
		expect(hidden(b)).toEqual([]);
		expect(hidden({ ...b, edit: createEditSession(readSharedWorkbook(b.doc)) })).toEqual([]);
		b.edit.deleteNamedSheetView(0, id);
		sync(a, b);
		// The view is gone for its user too, who is back in Default.
		expect(sheet(a).activeNamedView).toBeUndefined();
		expect(hidden(a)).toEqual([]);
		expect([...a.errors, ...b.errors]).toEqual([]);
	});

	it('keeps a filtered view through edits on both sides', () => {
		const [a, b] = pair();
		const id = keepView(a);
		sync(a, b);
		a.edit.showNamedSheetView(0, id);
		a.edit.setRangeValues(0, { row: 1, col: 1 }, [[31]]);
		b.edit.setRangeValues(0, { row: 3, col: 0 }, [['drop']]);
		b.edit.setFilterCriteria(0, 1, { values: ['20'] });
		sync(a, b);
		expect(column(b, 1)).toEqual([31, 20, 10]);
		expect(hidden(b)).toEqual([1, 3]);
		expect(sheet(a).activeNamedView?.id).toBe(id);
		// A remote filter is Default's; the view keeps its own criteria.
		expect(sheet(a).autoFilter?.columns).toEqual([{ offset: 0, values: ['keep'] }]);
		a.edit.showNamedSheetView(0);
		sync(a, b);
		expect(hidden(a)).toEqual([1, 3]);
		expect(hidden(b)).toEqual([1, 3]);
	});

	it('maps edits of a sorted view to the shared rows', () => {
		const [a, b] = pair();
		const id = a.edit.saveNamedSheetView(0, 'Sorted');
		a.edit.showNamedSheetView(0, id);
		a.edit.sort(0, parseRange('A1:B4')!, [{ col: 1 }], true);
		sync(a, b);
		expect(column(a, 1)).toEqual([10, 20, 30]);
		expect(column(b, 1)).toEqual([30, 20, 10]);
		a.edit.setRangeValues(0, { row: 1, col: 1 }, [[11]]);
		b.edit.setRangeValues(0, { row: 1, col: 1 }, [[33]]);
		sync(a, b);
		expect(column(b, 1)).toEqual([33, 20, 11]);
		expect(column(a, 1)).toEqual([11, 20, 33]);
		expect([...a.errors, ...b.errors]).toEqual([]);
	});

	it('shares a colour sort so that an editor without it leaves the view alone', () => {
		const [a, b] = pair();
		const id = a.edit.saveNamedSheetView(0, 'Red');
		a.edit.showNamedSheetView(0, id);
		const keys = [{ col: 1, sortOn: 'cellColor' as const, color: '#FF0000' }];
		a.edit.sort(0, parseRange('A1:B4')!, keys, true);
		sync(a, b);
		const levels = sheet(a).namedSheetViews![0]!.filters![0]!.sort!.levels;
		expect(levels[0]).toMatchObject({ offset: 1, sortBy: 'cellColor' });
		expect(sheet(b).namedSheetViews![0]!.filters![0]!.sort!.levels).toEqual(levels);
		// Released editors require `offset` in every level and skip an entry without one.
		const { sheets } = sharedWorkbook(b.doc);
		const room = JSON.stringify(childMap(sheets, [...sheets.keys()][0]!)!.toJSON());
		expect(room).toContain('"column":1');
		expect([...a.errors, ...b.errors, ...b.leftOut]).toEqual([]);
	});

	it('follows rows a collaborator inserts above the view', () => {
		const [a, b] = pair();
		const id = keepView(a);
		sync(a, b);
		a.edit.showNamedSheetView(0, id);
		b.edit.insertRows(0, 0, 1);
		sync(a, b);
		expect(hidden(b)).toEqual([]);
		expect(sheet(a).activeNamedView).toBeDefined();
		expect(hidden(a)).toEqual([3]);
	});

	it('leaves out a malformed list and keeps the local views', () => {
		const [a, b] = pair();
		keepView(a);
		sync(a, b);
		const { views } = sharedWorkbook(a.doc).parts;
		const [key] = [...views.keys()];
		views.set(key!, { i: 0, d: { id: 'x', name: 'Bad', filters: [{ id: 'f', columns: 'no' }] } });
		sync(a, b);
		expect(b.leftOut).toEqual(['views.entry']);
		expect(sheet(b).namedSheetViews?.map((view) => view.name)).toEqual(['Keep']);
	});

	it('keeps views saved at the same time', () => {
		const [a, b] = pair();
		const c = peer(createWorkbook(), a);
		for (const [p, name] of [
			[a, 'One'],
			[b, 'Two'],
			[c, 'one'],
		] as const)
			p.edit.saveNamedSheetView(0, name);
		sync(a, b, c);
		const names = viewNames(a);
		expect([...names].map((name) => name.toLowerCase()).sort()).toEqual(['one', 'one (2)', 'two']);
		expect(viewNames(b)).toEqual(names);
		expect(viewNames(c)).toEqual(names);
	});

	it('undoes and redoes the first view of a sheet on every peer', () => {
		const [a, b] = pair();
		a.edit.saveNamedSheetView(0, 'First');
		sync(a, b);
		expect(viewNames(b)).toEqual(['First']);
		expect(a.room.undo()).toBe(true);
		sync(a, b);
		expect(viewNames(a)).toEqual([]);
		expect(viewNames(b)).toEqual([]);
		a.room.redo();
		sync(a, b);
		expect(viewNames(a)).toEqual(['First']);
		expect(viewNames(b)).toEqual(['First']);
	});

	it('saves after a table a new view filters was converted to a range', async () => {
		const [a, b] = tablePair();
		const c = peer(createWorkbook(), a);
		// The table already has its revision id, so a view of it changes only the view.
		const first = a.edit.saveNamedSheetView(0, 'All');
		sync(a, b, c);
		b.edit.showNamedSheetView(0, first);
		b.edit.setFilterCriteria(0, 0, { values: ['keep'] }, 'Table1');
		const id = b.edit.saveNamedSheetView(0, 'Keep');
		a.edit.convertTableToRange(0, 'Table1');
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(sheet(p).tables).toEqual([]);
			expect(sheet(p).namedSheetViews).toEqual([
				{ id: first, name: 'All', filters: [] },
				{ id, name: 'Keep', filters: [] },
			]);
			const saved = await loadXlsx(await saveXlsx(p.edit.workbook));
			expect(saved.sheets[0]?.namedSheetViews?.map((view) => view.name)).toEqual(['All', 'Keep']);
		}
		await saveXlsx(readSharedWorkbook(a.doc));
		// The filter is still in the room: with the table back, so is the view's filter.
		a.room.undo();
		sync(a, b, c);
		for (const p of [a, b, c]) {
			expect(sheet(p).tables).toHaveLength(1);
			expect(sheet(p).namedSheetViews?.[1]?.filters).toMatchObject([
				{ tableId: sheet(p).tables[0]!.id, columns: [{ offset: 0, values: ['keep'] }] },
			]);
		}
		expect([...a.errors, ...b.errors, ...c.errors]).toEqual([]);
	});

	it('moves a new view with the AutoFilter a collaborator moved, and drops it when removed', async () => {
		const [a, b] = pair();
		keepView(b);
		a.edit.insertRows(0, 0, 1);
		sync(a, b);
		const ranges = (p: Peer) =>
			sheet(p).namedSheetViews?.map((v) => v.filters?.map((f) => f.range && formatRange(f.range)));
		expect(ranges(a)).toEqual([[formatRange(sheet(a).autoFilter!.range)]]);
		expect(ranges(b)).toEqual(ranges(a));
		b.edit.saveNamedSheetView(0, 'Again');
		sync(a, b);
		b.edit.saveNamedSheetView(0, 'Last');
		a.edit.setAutoFilter(0, undefined);
		sync(a, b);
		expect(sheet(b).autoFilter).toBeUndefined();
		expect(ranges(a)).toEqual([[], [], []]);
		expect(ranges(b)).toEqual([[], [], []]);
		await saveXlsx(a.edit.workbook);
		await saveXlsx(b.edit.workbook);
	});

	it.each([
		['no criteria', {}],
		['a value that is not a list', { values: 5 }],
		['a list of other values', { values: [{}] }],
		['a colour without its format', { color: { cellColor: true, dxfId: 3 } }],
		['a malformed format', { color: { cellColor: true, style: { fill: { type: 'gradient' } } } }],
		['a malformed colour', { color: { cellColor: false, style: { font: { color: { rgb: 5 } } } } }],
		['an icon the set does not have', { icon: { iconSet: '3Stars', iconId: 3 } }],
		['conditions without a value', { custom: { conditions: [{ operator: 'equal' }] } }],
	])('refuses a view with %s', async (_name, criteria) => {
		const [a, b] = pair();
		keepView(a);
		sync(a, b);
		const { views } = sharedWorkbook(a.doc).parts;
		const [key, entry] = [...views.entries()][0] as [string, { i: number; d: object }];
		const d = structuredClone(entry.d) as { filters: { columns: unknown[] }[] };
		d.filters[0]!.columns = [{ offset: 0, ...criteria }];
		views.set(key, { i: 0, d });
		sync(a, b);
		expect(b.leftOut).toEqual(['views.entry']);
		expect(sheet(b).namedSheetViews?.[0]?.filters?.[0]?.columns).toEqual([
			{ offset: 0, values: ['keep'] },
		]);
		await saveXlsx(b.edit.workbook);
	});

	it('refuses AutoFilter criteria that cannot be written', async () => {
		const [a, b] = pair();
		const sheets = sharedWorkbook(a.doc).sheets;
		const props = childMap(childMap(sheets, [...sheets.keys()][0]!)!, 'props')!;
		const af = props.get('af') as object;
		props.set('af', { ...af, columns: [{ offset: 0, values: 5 }] });
		sync(a, b);
		props.set('af', { ...af, columns: [], sortState: { range: 1, conditions: [] } });
		sync(a, b);
		expect(b.leftOut).toEqual(['settings.af', 'settings.af']);
		await saveXlsx(b.edit.workbook);
	});

	it('keeps the order of a sorted view when a remote change does nothing', () => {
		const [a, b] = pair();
		const id = a.edit.saveNamedSheetView(0, 'Sorted');
		a.edit.showNamedSheetView(0, id);
		a.edit.sort(0, parseRange('A1:B4')!, [{ col: 1 }], true);
		a.edit.setRangeValues(0, { row: 1, col: 1 }, [[99]]);
		sync(a, b);
		expect(column(a, 1)).toEqual([99, 20, 30]);
		a.changes.length = 0;
		// Known to the room but without effect on the workbook.
		sharedWorkbook(b.doc).sheets.set('junk', 1);
		sharedWorkbook(b.doc).book.set('unknown', 1);
		sync(a, b);
		expect(column(a, 1)).toEqual([99, 20, 30]);
		expect(a.changes).toEqual([]);
		a.edit.setRangeValues(0, { row: 1, col: 0 }, [['edited']]);
		sync(a, b);
		expect([1, 2, 3].map((row) => sheet(b).rows.get(row)?.get(0)?.value)).toEqual([
			'keep',
			'drop',
			'edited',
		]);
	});

	it('tells the grid when a remote change to the view moves its rows', () => {
		const [a, b] = pair();
		const id = keepView(a);
		sync(a, b);
		a.edit.showNamedSheetView(0, id);
		b.edit.showNamedSheetView(0, id);
		b.edit.setFilterCriteria(0, 0, { values: ['drop'] });
		a.changes.length = 0;
		sync(a, b);
		expect(hidden(a)).toEqual([1, 3]);
		expect(a.changes.map(({ structural }) => structural)).toEqual([true]);
	});

	it('reports edits on other sheets as they are while a view is sorted', () => {
		const a = peer(createWorkbook({ sheets: ['Sheet1', 'Other'] }));
		a.edit.setRangeValues(0, { row: 0, col: 0 }, [['N'], [2], [1]]);
		a.edit.setAutoFilter(0, parseRange('A1:A3')!);
		const b = peer(createWorkbook(), a);
		const id = a.edit.saveNamedSheetView(0, 'Sorted');
		a.edit.showNamedSheetView(0, id);
		a.edit.sort(0, parseRange('A1:A3')!, [{ col: 0 }], true);
		sync(a, b);
		a.changes.length = 0;
		b.edit.setRangeValues(1, { row: 4, col: 0 }, [[7]]);
		sync(a, b);
		expect(a.changes).toMatchObject([{ sheet: 1, structural: false }]);
		b.edit.setRangeValues(0, { row: 1, col: 0 }, [[5]]);
		sync(a, b);
		expect(a.changes[1]).toMatchObject({ structural: true });
	});

	it('keeps results of a filtered view out of the room and out of undo', () => {
		const [a, b] = pair();
		['=SUBTOTAL(9,B2:B4)', '=D10*2', '=SUM(B2:B4)'].forEach((text, i) =>
			a.edit.setCellInput(0, 9, 3 + i, text),
		);
		const id = keepView(a);
		sync(a, b);
		const results = (p: Peer) =>
			[3, 4, 5].map((col) => {
				const book = readSharedWorkbook(p.doc);
				return book.sheets[0]?.rows.get(9)?.get(col)?.value;
			});
		const shown = (p: Peer) => [3, 4, 5].map((col) => sheet(p).rows.get(9)?.get(col)?.value);
		expect(results(a)).toEqual([60, 120, 60]);
		expect(undoSteps(a, () => a.edit.showNamedSheetView(0, id))).toBe(0);
		expect(shown(a)).toEqual([40, 80, 60]);
		expect(results(a)).toEqual([60, 120, 60]);
		// Other edits, a new formula included, leave the view's results out too.
		a.edit.setCellInput(0, 9, 6, '=SUBTOTAL(9,B2:B4)');
		a.edit.insertRows(0, 20, 1);
		a.edit.setRangeValues(0, { row: 1, col: 1 }, [[31]]);
		sync(a, b);
		expect(shown(a)).toEqual([41, 82, 61]);
		expect(shown(b)).toEqual([61, 122, 61]);
		expect(sheet(b).rows.get(9)?.get(6)?.value).toBe(61);
		expect(JSON.stringify([...cellsOf(a).entries()])).not.toMatch(/"v":(4[01]|8[02])\b/);
		expect(undoSteps(a, () => a.edit.showNamedSheetView(0))).toBe(0);
		expect(results(a)).toEqual([61, 122, 61]);
	});

	it('publishes the views of a peer whose older room begins to share them', () => {
		const [old] = pair();
		const file = createEditSession(createWorkbook({ sheets: ['Sheet1'] }));
		file.saveNamedSheetView(0, 'FromFile');
		sharedWorkbook(old.doc).meta.delete('views');
		const a = peer(file.workbook, old);
		const c = peer(createWorkbook(), old);
		expect(viewNames(a)).toEqual(['FromFile']);
		c.edit.setCellValue(0, 5, 0, 'typed');
		sync(a, c);
		sync(a, c);
		expect(viewNames(a)).toEqual(['FromFile']);
		expect(viewNames(c)).toEqual(['FromFile']);
		expect(a.room.canUndo()).toBe(false);
		c.edit.deleteNamedSheetView(0, sheet(c).namedSheetViews![0]!.id);
		sync(a, c);
		expect(viewNames(a)).toEqual([]);
	});

	it('leaves entries it does not read alone', () => {
		const [a, b] = pair();
		keepView(a);
		sync(a, b);
		const { views } = sharedWorkbook(b.doc).parts;
		const [key, entry] = [...views.entries()][0] as [string, { i: number; d: object }];
		const prefix = key.slice(0, key.indexOf('/') + 1);
		const later = guid(1);
		const known = { ...entry.d, id: later, name: 'Later' };
		const unknown = [
			{ id: guid(2), range: parseRange('A1:B4'), columns: [{ offset: 0, later: 1 }] },
		];
		b.doc.transact(() => {
			views.set(prefix + later, { i: 1, d: { ...known, filters: unknown } });
			for (let i = 0; i < 300; i++) {
				const id = guid(100 + i);
				views.set(prefix + id, { i: 2 + i, d: { id, name: `View ${i}`, filters: [] } });
			}
		}, 'remote');
		sync(a, b);
		expect(sheet(a).namedSheetViews).toHaveLength(256);
		a.edit.saveNamedSheetView(0, 'Mine');
		sync(a, b);
		expect(sharedWorkbook(a.doc).parts.views.size).toBe(303);
		expect(views.get(prefix + later)).toEqual({ i: 1, d: { ...known, filters: unknown } });
	});

	it('takes one view of ids that differ only in case', async () => {
		const [a, b] = pair();
		const { views } = sharedWorkbook(b.doc).parts;
		const prefix = `${[...sharedWorkbook(b.doc).sheets.keys()][0]}/`;
		const id = guid(0xabcdef);
		b.doc.transact(() => {
			views.set(prefix + id, { i: 0, d: { id, name: 'One', filters: [] } });
			const lower = id.toLowerCase();
			views.set(prefix + lower, { i: 1, d: { id: lower, name: 'Two', filters: [] } });
			views.set(`${prefix}plain`, { i: 2, d: { id: 'plain', name: 'Three', filters: [] } });
		}, 'remote');
		sync(a, b);
		expect(viewNames(a)).toEqual(['One']);
		const saved = await loadXlsx(await saveXlsx(a.edit.workbook));
		expect(viewNames({ ...a, edit: createEditSession(saved) })).toEqual(['One']);
		expect(saved.sheets[0]?.preserved.has('source:lockedSheetViews')).toBe(false);
	});

	it('keeps a table or AutoFilter removed while its first view is saved', async () => {
		const [a, b] = tablePair();
		b.edit.saveNamedSheetView(0, 'First');
		a.edit.convertTableToRange(0, 'Table1');
		sync(a, b);
		for (const p of [a, b]) expect(sheet(p).tables).toEqual([]);
		const [c, d] = pair();
		d.edit.saveNamedSheetView(0, 'First');
		c.edit.setAutoFilter(0, undefined);
		sync(c, d);
		for (const p of [c, d]) expect(sheet(p).autoFilter).toBeUndefined();
	});

	it('matches views to tables added at once', () => {
		const [a, b] = pair();
		a.edit.setAutoFilter(0, undefined);
		sync(a, b);
		a.edit.setRangeValues(0, { row: 0, col: 4 }, [['Left'], ['x'], ['y']]);
		a.edit.createTable(0, parseRange('E1:E3')!, true);
		b.edit.setRangeValues(0, { row: 0, col: 6 }, [['Right'], ['x'], ['y']]);
		b.edit.createTable(0, parseRange('G1:G3')!, true);
		a.edit.saveNamedSheetView(0, 'A');
		b.edit.saveNamedSheetView(0, 'B');
		sync(a, b);
		for (const p of [a, b]) {
			const columns = Object.fromEntries(
				sheet(p).namedSheetViews!.map((view) => [
					view.name,
					sheet(p).tables.find(({ id }) => id === view.filters?.[0]?.tableId)?.range.start.col,
				]),
			);
			expect(columns).toEqual({ A: 4, B: 6 });
		}
	});

	it('names regions by the same id in the view and in the saved table and filter', async () => {
		const [a] = tablePair();
		a.edit.setRangeValues(0, { row: 0, col: 4 }, [['F'], [1], [2]]);
		a.edit.setAutoFilter(0, parseRange('E1:E3')!);
		a.edit.saveNamedSheetView(0, 'One');
		a.edit.saveNamedSheetView(0, 'Two');
		const saved = (await loadXlsx(await saveXlsx(a.edit.workbook))).sheets[0]!;
		const ids = [saved.autoFilter?.uid, saved.tables[0]?.filterUid];
		expect(ids.every(Boolean)).toBe(true);
		for (const view of saved.namedSheetViews!)
			expect(view.filters?.map((filter) => filter.id)).toEqual(ids);
	});

	it('marks results of a room a host saves without calculating as stale', async () => {
		const [a, b] = pair();
		expect(readSharedWorkbook(a.doc).valuesStale).toBeUndefined();
		a.edit.setCellInput(0, 9, 3, '=SUM(B2:B4)');
		sync(a, b);
		b.edit.setCellValue(0, 1, 1, 100);
		sync(a, b);
		const read = readSharedWorkbook(a.doc);
		expect(read.valuesStale).toBe(true);
		expect((await loadXlsx(await saveXlsx(read))).fullCalcOnLoad).toBe(true);
		// A session on it calculates everything before it calls the results current.
		const edit = createEditSession(read);
		edit.setCellValue(0, 20, 0, 1);
		expect(read.sheets[0]?.rows.get(9)?.get(3)?.value).toBe(130);
		expect(read.valuesStale).toBeUndefined();
	});
});
