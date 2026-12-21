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
});
