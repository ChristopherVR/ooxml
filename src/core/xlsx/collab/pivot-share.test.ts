import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { EditSession } from '../edit/types';
import type { PivotTable, Workbook } from '../model';
import { pivotValueKey } from '../pivot/data';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { type WorkbookCollabHost, bindWorkbookSession } from './bind';
import { pivotSpec } from './pivot-spec';

interface Peer {
	doc: Y.Doc;
	edit: EditSession;
	/** In a room the binding undoes, not the session. */
	undo: () => boolean;
}

/** A peer bound to a new room, or joining the room `from` is in (it adopts what is there). */
function peer(workbook: Workbook, from?: Peer): Peer {
	const doc = new Y.Doc();
	if (from) Y.applyUpdate(doc, Y.encodeStateAsUpdate(from.doc));
	const host = {
		doc,
		synced: true,
		canWrite: () => true,
		on: () => () => undefined,
		updatePresence: () => undefined,
		peers: () => [],
	} as unknown as WorkbookCollabHost;
	const edit = createEditSession(workbook);
	const { undo } = bindWorkbookSession(host, edit);
	return { doc, edit, undo };
}

function sync(...peers: Peer[]): void {
	for (const a of peers)
		for (const b of peers)
			if (a !== b) Y.applyUpdate(b.doc, Y.encodeStateAsUpdate(a.doc, Y.encodeStateVector(b.doc)));
}

function dataBook(): Workbook {
	const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
	const edit = createEditSession(workbook);
	[
		['Category', 'Region', 'Amount'],
		['Fruit', 'East', 10],
		['Fruit', 'West', 20],
		['Veg', 'East', 5],
		['Veg', 'West', 15],
	].forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, String(value))));
	return workbook;
}

/** A seeds the room with the data; B joins with an empty workbook and adopts it. */
function pair(): [Peer, Peer] {
	const a = peer(dataBook());
	const b = peer(createWorkbook(), a);
	return [a, b];
}

const pivotsOf = (p: Peer, sheet = 1): PivotTable[] =>
	p.edit.workbook.sheets[sheet]?.pivotTables ?? [];
const text = (p: Peer, row: number, col: number, sheet = 1) =>
	getCell(p.edit.workbook.sheets[sheet]!, row, col)?.value;

describe('sharing PivotTables', () => {
	it('shares create, field changes, layout, filters, refresh and delete', () => {
		const [a, b] = pair();
		const name = a.edit.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C5', rowField: 'Category', valueField: 'Amount' },
		);
		sync(a, b);
		expect(pivotsOf(b).map((pivot) => pivot.name)).toEqual([name]);
		expect(pivotsOf(b)[0]?.records).toEqual(pivotsOf(a)[0]?.records);
		expect(pivotsOf(b)[0]?.partName).toBeUndefined();
		expect(text(b, 1, 0)).toBe('Fruit');

		b.edit.updatePivotTable(1, name, { columnField: 'Region', layout: 'tabular' });
		sync(a, b);
		expect(pivotsOf(a)[0]).toMatchObject({ columnField: 'Region', layout: 'tabular' });

		a.edit.updatePivotTable(1, name, { itemFilters: [{ field: 'Category', hidden: ['Veg'] }] });
		sync(a, b);
		expect(pivotsOf(b)[0]?.itemFilters).toEqual([{ field: 'Category', hidden: ['Veg'] }]);

		a.edit.setCellInput(0, 1, 2, '100');
		// B refreshes once A's edit has reached it, so the shared records carry the new amount.
		sync(a, b);
		b.edit.refreshPivotTable(1, name);
		sync(a, b);
		expect(pivotsOf(a)[0]?.records[0]).toEqual(['Fruit', 'East', 100]);

		b.edit.deletePivotTable(1, name);
		sync(a, b);
		expect(pivotsOf(a)).toEqual([]);
	});

	it('keeps concurrent edits to two PivotTables', () => {
		const [a, b] = pair();
		const first = a.edit.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C5', rowField: 'Category', valueField: 'Amount' },
		);
		const second = a.edit.createPivotTable(
			1,
			{ row: 0, col: 6 },
			{ source: 'Data!A1:C5', rowField: 'Region', valueField: 'Amount' },
		);
		sync(a, b);
		a.edit.updatePivotTable(1, first, { layout: 'outline' });
		b.edit.updatePivotTable(1, second, { layout: 'tabular' });
		sync(a, b);
		for (const p of [a, b]) {
			const byName = new Map(pivotsOf(p).map((pivot) => [pivot.name, pivot]));
			expect(byName.get(first)?.layout).toBe('outline');
			expect(byName.get(second)?.layout).toBe('tabular');
		}
	});

	it('keeps a PivotTable with a timeline range and a date filter on one field local', () => {
		const [a, b] = pair();
		a.edit.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C5', rowField: 'Category', valueField: 'Amount' },
		);
		const sheet = a.edit.workbook.sheets[1]!;
		const both = {
			...sheet.pivotTables![0]!,
			dateFilter: { field: 'Category', start: 45_000, end: 45_100 },
			condition: { kind: 'dateOlderThan' as const, value: 45_050 },
		};
		sheet.pivotTables = [both];
		expect(pivotSpec.encode(both)).toBeUndefined();
		a.edit.setCellInput(1, 20, 0, 'note');
		a.edit.addSheet('Notes');
		sync(a, b);
		expect(pivotsOf(a)).toEqual([both]);
		// While sharing it neither changes nor is refreshed, as only its cells would travel.
		const cells = text(a, 1, 1);
		expect(() => a.edit.updatePivotTable(1, both.name, { condition: null })).toThrow(/not shared/);
		a.edit.setCellInput(0, 1, 2, '100');
		expect(a.edit.refreshAllPivotTables()).toMatchObject([
			{ sheet: 1, name: both.name, reason: expect.stringContaining('not shared') },
		]);
		expect(text(a, 1, 1)).toBe(cells);
		expect(pivotsOf(a)).toEqual([both]);
		sync(a, b);
		expect(pivotsOf(b)).toEqual([]);
	});

	it('replaces an unshared PivotTable by the one of its name that the room has', async () => {
		const seed = dataBook();
		const name = createEditSession(seed).createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C5', rowField: 'Category', valueField: 'Amount' },
		);
		const bytes = await saveXlsx(seed);
		const a = peer(await loadXlsx(bytes));
		const mine = await loadXlsx(bytes);
		const local = mine.sheets[1]!.pivotTables![0]!;
		mine.sheets[1]!.pivotTables = [
			{
				...local,
				dateFilter: { field: 'Category', start: 45_000, end: 45_100 },
				condition: { kind: 'dateOlderThan', value: 45_050 },
			},
		];
		const b = peer(mine, a);
		sync(a, b);
		expect(pivotsOf(b).map((pivot) => pivot.name)).toEqual([name]);
		expect(pivotsOf(b)[0]?.condition).toBeUndefined();
		expect(pivotsOf(b)[0]?.partName).toBe(local.partName);
		expect(text(b, 1, 0)).toBe('Fruit');
		const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(saved.sheets[1]?.pivotTables).toHaveLength(1);
	});

	it('keeps a PivotTable over the size limit local and never clears it', () => {
		const [a, b] = pair();
		const name = a.edit.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C5', rowField: 'Category', valueField: 'Amount' },
		);
		const sheet = a.edit.workbook.sheets[1]!;
		const big = {
			...sheet.pivotTables![0]!,
			records: Array.from({ length: 300_000 }, () => ['Fruit', 'East', 1]),
		};
		sheet.pivotTables = [big];
		expect(pivotSpec.encode(big)).toBeUndefined();
		a.edit.setCellInput(1, 20, 0, 'note');
		a.edit.addSheet('Notes');
		sync(a, b);
		expect(pivotsOf(a)).toEqual([big]);
		expect(pivotsOf(a)[0]?.name).toBe(name);
		expect(pivotsOf(b)).toEqual([]);
	});

	it('marks a loaded PivotTable for rewriting when a peer changes it, and saves it', async () => {
		const seed = dataBook();
		createEditSession(seed).createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C5', rowField: 'Category', valueField: 'Amount' },
		);
		const bytes = await saveXlsx(seed);
		const a = peer(await loadXlsx(bytes));
		const b = peer(await loadXlsx(bytes), a);
		const name = pivotsOf(a)[0]!.name;
		expect(pivotsOf(b)[0]?.partName).toBeDefined();
		a.edit.updatePivotTable(1, name, { layout: 'tabular' });
		sync(a, b);
		expect(pivotsOf(b)[0]).toMatchObject({ layout: 'tabular', dirty: true });
		expect(pivotsOf(b)[0]?.partName).toBeDefined();
		const reopened = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(reopened.sheets[1]?.pivotTables?.[0]?.layout).toBe('tabular');
	});

	/** The same saved workbook for two people: a report by category with a timeline and a slicer. */
	async function connected(): Promise<[Peer, Peer]> {
		const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
		const edit = createEditSession(workbook);
		[
			['Category', 'Amount', 'Day'],
			['Fruit', '10', '2025-01-15'],
			['Veg', '5', '2025-02-10'],
			['Fruit', '7', '2025-03-20'],
		].forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, value)));
		const pivot = edit.createPivotTable(
			1,
			{ row: 0, col: 0 },
			{ source: 'Data!A1:C4', rowField: 'Category', valueField: 'Amount' },
		);
		edit.insertTimeline(1, { pivot, field: 'Day' });
		edit.insertSlicer(1, { kind: 'pivot', pivot, field: 'Category' });
		const bytes = await saveXlsx(workbook);
		const a = peer(await loadXlsx(bytes));
		return [a, peer(await loadXlsx(bytes), a)];
	}
	const RANGE = { start: '2025-02-01T00:00:00', end: '2025-02-28T00:00:00' };
	const timeline = (workbook: Workbook) => workbook.slicers!.timelineCaches[0]!;

	it('moves the timeline and slicer of a peer with the filters of their report', async () => {
		const [a, b] = await connected();
		const slicer = b.edit.workbook.slicers!.caches[0]!.name;
		a.edit.setTimelineSelection(timeline(a.edit.workbook).name, RANGE);
		sync(a, b);
		expect(timeline(b.edit.workbook)).toMatchObject({
			selection: RANGE,
			filterType: 'dateBetween',
		});
		const update = Y.encodeStateAsUpdate(b.doc);
		sync(a, b);
		expect(Y.encodeStateAsUpdate(b.doc)).toEqual(update);

		const reopened = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(timeline(reopened).selection).toEqual(RANGE);
		b.edit.setTimelineSelection(timeline(b.edit.workbook).name, null);
		// Both at the same moment is in pivot-merge.test.ts.
		sync(a, b);
		a.edit.setSlicerSelection(slicer, [pivotValueKey('Fruit')]);
		sync(a, b);
		for (const p of [a, b]) {
			const filtered = pivotsOf(p)[0]!;
			const selection = timeline(p.edit.workbook).selection;
			expect(selection !== undefined).toBe(filtered.dateFilter !== undefined);
		}
		const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(saved.slicers?.timelines).toHaveLength(1);
		expect(saved.slicers?.slicers).toHaveLength(1);
	});

	it('keeps the timeline when the report of the room replaces an unshared one', async () => {
		const [a, b] = await connected();
		a.edit.setTimelineSelection(timeline(a.edit.workbook).name, RANGE);
		const mine = await loadXlsx(await saveXlsx(b.edit.workbook));
		const sheet = mine.sheets[1]!;
		sheet.pivotTables = [
			{
				...sheet.pivotTables![0]!,
				dateFilter: { field: 'Day', start: 45_658, end: 45_688 },
				condition: { kind: 'dateOlderThan', value: 45_700, field: 'Day' },
			},
		];
		timeline(mine).selection = { start: '2025-01-01T00:00:00', end: '2025-01-31T00:00:00' };
		const c = peer(mine, a);
		expect(timeline(c.edit.workbook).selection).toEqual(RANGE);
		const saved = await loadXlsx(await saveXlsx(c.edit.workbook));
		expect(saved.slicers?.timelines).toHaveLength(1);
	});

	it('takes the bounds of the timeline from the refreshed records', async () => {
		const [a, b] = await connected();
		expect(timeline(b.edit.workbook).bounds.end).toBe('2026-01-01T00:00:00');
		a.edit.setCellInput(0, 3, 2, '2026-05-20');
		a.edit.refreshPivotTable(1, pivotsOf(a)[0]!.name);
		const range = { start: '2026-05-01T00:00:00', end: '2026-05-31T00:00:00' };
		a.edit.setTimelineSelection(timeline(a.edit.workbook).name, range);
		sync(a, b);
		expect(timeline(b.edit.workbook)).toMatchObject({
			selection: range,
			bounds: { start: '2025-01-01T00:00:00', end: '2027-01-01T00:00:00' },
		});
		const reopened = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(timeline(reopened).bounds.end).toBe('2027-01-01T00:00:00');
	});

	/** One slicer on two reports of one cache, in a saved workbook two people opened. */
	async function onTwoReports(): Promise<[Peer, Peer]> {
		const workbook = dataBook();
		const edit = createEditSession(workbook);
		const options = { source: 'Data!A1:C5', rowField: 'Category', valueField: 'Amount' };
		const first = edit.createPivotTable(1, { row: 0, col: 0 }, { ...options, name: 'First' });
		edit.createPivotTable(1, { row: 0, col: 6 }, { ...options, name: 'Second' });
		const pivots = workbook.sheets[1]!.pivotTables!;
		for (const pivot of pivots) pivot.cacheId = 0;
		edit.insertSlicer(1, { kind: 'pivot', pivot: first, field: 'Category' });
		workbook.slicers!.caches[0]!.source = {
			kind: 'pivot',
			pivotCacheId: pivots[0]!.slicerCacheId!,
			pivots: pivots.map(({ name }) => ({ tabId: workbook.sheets[1]!.sheetId, name })),
		};
		const bytes = await saveXlsx(workbook);
		const a = peer(await loadXlsx(bytes));
		return [a, peer(await loadXlsx(bytes), a)];
	}
	const connections = (workbook: Workbook) => {
		const source = workbook.slicers?.caches[0]?.source;
		return source?.kind === 'pivot' ? source.pivots.map(({ name }) => name) : [];
	};

	it('disconnects a report that reuses the name of a deleted one with another source', async () => {
		for (const both of [false, true]) {
			const [a, b] = await onTwoReports();
			expect(connections(b.edit.workbook)).toEqual(['First', 'Second']);
			const id = pivotsOf(b)[1]!.slicerCacheId;
			a.edit.deletePivotTable(1, 'First');
			a.edit.createPivotTable(
				1,
				{ row: 0, col: 0 },
				{ name: 'First', source: 'Data!A1:C3', rowField: 'Category', valueField: 'Amount' },
			);
			if (both) a.edit.updatePivotTable(1, 'Second', { layout: 'tabular' });
			sync(a, b);
			expect(connections(b.edit.workbook)).toEqual(['Second']);
			const named = (name: string) => pivotsOf(b).find((pivot) => pivot.name === name);
			expect(named('First')?.slicerCacheId).toBeUndefined();
			expect(named('Second')?.slicerCacheId).toBe(id);
			const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
			expect(saved.slicers?.slicers).toHaveLength(1);
			expect(connections(saved)).toEqual(['Second']);
			expect(saved.sheets[1]?.pivotTables).toHaveLength(2);
		}
	});

	it('keeps a slicer on two reports when their source is renamed or moved', async () => {
		const [a, b] = await onTwoReports();
		const id = pivotsOf(b)[0]!.slicerCacheId;
		a.edit.renameSheet(0, 'Numbers');
		sync(a, b);
		a.edit.insertRows(0, 2, 1);
		sync(a, b);
		expect(pivotsOf(b).map(({ source }) => source)).toEqual(
			pivotsOf(a).map(({ source }) => source),
		);
		expect(pivotsOf(b)[0]?.source).toContain('Numbers');
		expect(connections(b.edit.workbook)).toEqual(['First', 'Second']);
		for (const p of [a, b])
			expect(pivotsOf(p).map(({ slicerCacheId }) => slicerCacheId)).toEqual([id, id]);
		const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(connections(saved)).toEqual(['First', 'Second']);
	});

	it('keeps a slicer on two reports when the deletion of one is undone', async () => {
		const [a, b] = await onTwoReports();
		a.edit.deletePivotTable(1, 'First');
		sync(a, b);
		expect(a.undo()).toBe(true);
		sync(a, b);
		expect(pivotsOf(b)).toHaveLength(2);
		expect(connections(b.edit.workbook)).toEqual(['First', 'Second']);
		const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(connections(saved)).toEqual(['First', 'Second']);
	});

	it('saves a slicer whose reports no longer have the same data', async () => {
		const [a, b] = await onTwoReports();
		a.edit.setCellInput(0, 1, 2, '99');
		// A joined without the pivot cache, so a refresh reaches one report only.
		for (const pivot of pivotsOf(a)) delete pivot.cacheId;
		a.edit.refreshPivotTable(1, 'First');
		sync(a, b);
		const [first, second] = pivotsOf(b);
		expect(first?.records).not.toEqual(second?.records);
		expect(connections(b.edit.workbook)).toEqual(['First', 'Second']);
		const saved = await loadXlsx(await saveXlsx(b.edit.workbook));
		expect(saved.sheets[1]?.pivotTables).toHaveLength(2);
		expect(saved.slicers?.slicers).toHaveLength(1);
		expect(connections(saved)).toEqual(['First']);
		const ids = saved.sheets[1]!.pivotTables!.map(({ slicerCacheId }) => slicerCacheId);
		expect(new Set(ids).size).toBe(2);
		// The open workbook keeps both, so a refresh of the other one brings them together again.
		expect(connections(b.edit.workbook)).toEqual(['First', 'Second']);
	});

	it('leaves the timeline alone when a peer sends no date range', async () => {
		const [a, b] = await connected();
		const pivot = pivotsOf(b)[0]!;
		const send = (dateFilter: unknown): void => {
			const map = a.doc.getMap<{ i: number; d: object }>('xlsx:pivots');
			for (const [key, entry] of [...map.entries()])
				map.set(key, { ...entry, d: { ...entry.d, dateFilter } });
			sync(a, b);
		};
		// Day 0 and 60 of the 1900 date system are no real dates.
		for (const [start, end] of [
			[45_700, 1e300],
			[0, 45_700],
			[60, 45_700],
			[1, 2_958_466],
		]) {
			send({ field: 'Day', start, end });
			expect(timeline(b.edit.workbook).selection).toBeUndefined();
		}
		b.edit.workbook.date1904 = true;
		send({ field: 'Day', start: 1, end: 2_957_004 });
		expect(timeline(b.edit.workbook).selection).toBeUndefined();
		b.edit.workbook.date1904 = false;
		const encoded = pivotSpec.encode(pivot) as object;
		expect(pivotSpec.decode(encoded)).toBeDefined();
		for (const bad of [
			{ dateFilter: { field: 'Day', start: '1', end: 2 } },
			{ moreDateFilters: 5 },
			{ moreConditions: 5 },
			{ itemFilters: [{ field: 'Category', hidden: 'Veg' }] },
			{ dateFields: {} },
			{ slicerCacheId: -1 },
			{ source: '' },
			{ source: null },
			{ location: { start: { row: 5, col: 0 }, end: { row: 0, col: 0 } } },
			{ layout: 'wide' },
			{ secondRowField: null },
			{ moreRowFields: 'Category' },
			{ subtotals: 'yes' },
			{ valuesPosition: 1.5 },
			{ additionalValues: [{ field: 'Amount' }] },
			{ additionalValues: new Array(1) },
			{ pageFilter: { field: 5 } },
			{ fieldGroups: [{ field: 'Amount', start: 0, end: 10, by: null }] },
			{ dateGroups: [{ field: 'Category', by: 'years' }] },
			{ calculatedItems: [{ field: 'Category', name: 'x' }] },
			{ captions: { grandTotal: 1 } },
			{ captions: { functions: { sum: {} } } },
			{ display: { style: 'PivotStyleLight16' } },
			{ condition: { value: 1 } },
			{ moreConditions: [null] },
		])
			expect(pivotSpec.decode({ ...encoded, ...bad })).toBeUndefined();
	});

	it('refuses malformed entries', () => {
		expect(pivotSpec.decode({ name: 'P', records: 'x' })).toBeUndefined();
		expect(
			pivotSpec.decode({
				name: 'P',
				source: 'Data!A1:B2',
				rowField: 'a',
				valueField: 'b',
				valueCaption: 'Sum of b',
				aggregate: 'eval',
				location: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } },
				fields: ['a', 'b'],
				records: [],
			}),
		).toBeUndefined();
	});
});
