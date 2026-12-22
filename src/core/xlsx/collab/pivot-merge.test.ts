// Two people change one PivotTable at the same moment: the definition is one value and its cells are
// many, so without a redraw a sheet could show numbers of both.
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { unzipSync, strFromU8 } from 'fflate';
import { formatAddress, rangeContains } from '../address';
import { forEachCell, getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { PivotTable, Workbook } from '../model';
import { pivotGrid } from '../pivot/aggregate';
import { pivotValueKey } from '../pivot/data';
import { pivotOutputMixed } from '../pivot/output-marks';
import { loadXlsx } from '../read/index';
import { styleAt } from '../styles';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { readSharedWorkbook } from './adapter';
import { type Peer, peer, sync } from './test-support/peers';

const NAME = 'PivotTable1';

function book(): Workbook {
	const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
	const edit = createEditSession(workbook);
	[
		['Category', 'Region', 'Amount'],
		['Fruit', 'East', '10'],
		['Fruit', 'West', '20'],
		['Veg', 'East', '5'],
		['Veg', 'West', '15'],
		['Nuts', 'North', '40'],
	].forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, value)));
	edit.createPivotTable(
		1,
		{ row: 0, col: 0 },
		{ source: 'Data!A1:C6', rowField: 'Category', valueField: 'Amount', name: NAME },
	);
	return workbook;
}

/** Peers in one room; the highest client id wins a write made at the same moment. */
function room(...ids: number[]): Peer[] {
	const out: Peer[] = [];
	for (const id of ids) out.push(peer(out.length ? createWorkbook() : book(), out[0], id));
	sync(...out);
	return out;
}

const report = (p: Peer): PivotTable => p.edit.workbook.sheets[1]!.pivotTables![0]!;
const shown = (p: Peer): Record<string, unknown> => {
	const out: Record<string, unknown> = {};
	forEachCell(p.edit.workbook.sheets[1]!, (cell, row, col) => {
		if (cell.value !== null) out[`${row}:${col}`] = cell.value;
	});
	return out;
};
/** Everything the definition gives, and nothing else but `others`. */
function expectDrawn(p: Peer, others: Record<string, unknown> = {}): void {
	const pivot = report(p);
	const want: Record<string, unknown> = { ...others };
	pivotGrid(pivot).values.forEach((line, r) =>
		line.forEach((value, c) => {
			if (value !== null)
				want[`${pivot.location.start.row + r}:${pivot.location.start.col + c}`] = value;
		}),
	);
	expect(shown(p)).toEqual(want);
	expect(pivotOutputMixed(pivot)).toBe(false);
	expect(p.errors).toEqual([]);
}
const send = (from: Peer, to: Peer) =>
	Y.applyUpdate(to.doc, Y.encodeStateAsUpdate(from.doc, Y.encodeStateVector(to.doc)));

/** A makes the report smaller, B larger, before either hears of the other. */
function clash(a: Peer, b: Peer): void {
	a.edit.updatePivotTable(1, NAME, {
		itemFilters: [{ field: 'Category', hidden: ['Veg', 'Nuts'] }],
	});
	b.edit.updatePivotTable(1, NAME, { columnField: 'Region', layout: 'tabular' });
}

const cacheXml = (bytes: Uint8Array): string =>
	Object.entries(unzipSync(bytes))
		.filter(([name]) => name.includes('pivotCacheDefinition') && name.endsWith('.xml'))
		.map(([, data]) => strFromU8(data))
		.join('');

describe('two people changing one PivotTable at the same moment', () => {
	for (const [winner, ids] of [
		['the larger report', [1, 2]],
		['the smaller report', [2, 1]],
	] as const)
		for (const first of ['a', 'b'] as const)
			it(`draws ${winner} when ${first} hears of the other first`, () => {
				const [a, b] = room(...ids) as [Peer, Peer];
				clash(a, b);
				if (first === 'a') {
					send(b, a);
					expectDrawn(a);
					send(a, b);
				} else {
					send(a, b);
					expectDrawn(b);
					send(b, a);
				}
				sync(a, b);
				for (const p of [a, b]) expectDrawn(p);
				expect(shown(a)).toEqual(shown(b));
				expect(report(a).columnField).toBe(winner === 'the larger report' ? 'Region' : undefined);
				// The exchange ends: nobody has anything more to say.
				const state = Y.encodeStateVector(a.doc);
				sync(a, b);
				expect(Y.encodeStateVector(a.doc)).toEqual(state);
				expect(Y.encodeStateVector(b.doc)).toEqual(state);
			});

	it('settles among three peers who all changed it, whoever hears what first', () => {
		for (const ids of [
			[1, 2, 3],
			[3, 1, 2],
			[2, 3, 1],
		]) {
			const [a, b, c] = room(...ids) as [Peer, Peer, Peer];
			clash(a, b);
			c.edit.updatePivotTable(1, NAME, { rowField: 'Region', layout: 'outline' });
			send(a, c);
			send(b, a);
			send(c, b);
			sync(a, b, c);
			sync(a, b, c);
			for (const p of [a, b, c]) expectDrawn(p);
			expect(shown(a)).toEqual(shown(b));
			expect(shown(a)).toEqual(shown(c));
		}
	});

	it('gives a peer who did nothing no undo step', () => {
		const [a, b, c] = room(1, 2, 3) as [Peer, Peer, Peer];
		clash(a, b);
		sync(a, b, c);
		expectDrawn(c);
		expect(c.room.canUndo()).toBe(false);
		// Theirs is still the one edit each made (the first undo of A is the seeding peer's).
		expect(b.room.undo()).toBe(true);
		expect(b.room.canUndo()).toBe(false);
	});

	it('shows a viewer the redrawn report without writing for them', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		const viewer = peer(createWorkbook(), a, 9, false);
		clash(a, b);
		send(a, viewer);
		send(b, viewer);
		expectDrawn(viewer);
		expect(viewer.doc.store.clients.has(9)).toBe(false);
		sync(a, b, viewer);
		for (const p of [a, b, viewer]) expectDrawn(p);
		expect(viewer.doc.store.clients.has(9)).toBe(false);
	});

	for (const ids of [
		[1, 2],
		[2, 1],
	] as const)
		for (const who of ['a', 'b'] as const)
			it(`stays whole when ${who} undoes and redoes, with ids ${ids.join(' and ')}`, () => {
				const [a, b] = room(...ids) as [Peer, Peer];
				clash(a, b);
				sync(a, b);
				const merged = shown(a);
				const one = who === 'a' ? a : b;
				const won = (who === 'a' ? ids[0] : ids[1]) === 2;
				expect(one.room.undo()).toBe(true);
				expectDrawn(one);
				sync(a, b);
				for (const p of [a, b]) expectDrawn(p);
				// Undoing the change that won brings back the report from before it.
				if (won) {
					expect(report(a).columnField).toBeUndefined();
					expect(report(a).itemFilters ?? []).toEqual([]);
				} else expect(shown(a)).toEqual(merged);
				if (one.room.redo()) expectDrawn(one);
				sync(a, b);
				for (const p of [a, b]) expectDrawn(p);
				expect(shown(a)).toEqual(shown(b));
				if (won) expect(shown(a)).toEqual(merged);
			});

	it('saves a report that opens editable right after the merge', async () => {
		for (const ids of [
			[1, 2],
			[2, 1],
		] as const) {
			const [a, b] = room(...ids) as [Peer, Peer];
			clash(a, b);
			send(a, b);
			const bytes = await saveXlsx(b.edit.workbook);
			expect(cacheXml(bytes)).not.toContain('refreshOnLoad');
			const opened = await loadXlsx(bytes);
			expect(opened.sheets[1]?.pivotTables).toHaveLength(1);
		}
	});

	it('keeps what somebody typed where the report grew, and says it needs a refresh', async () => {
		for (const ids of [
			[1, 2],
			[2, 1],
		] as const) {
			const [a, b] = room(...ids) as [Peer, Peer];
			b.edit.updatePivotTable(1, NAME, { columnField: 'Region', layout: 'tabular' });
			const { end } = report(b).location;
			const typed = { row: end.row, col: end.col };
			expect(rangeContains(report(a).location, typed)).toBe(false);
			a.edit.setCellInput(1, typed.row, typed.col, '777');
			// A free cell beside both reports is never touched.
			a.edit.setCellInput(1, 20, 0, 'note');
			sync(a, b);
			sync(a, b);
			const kept = getCell(a.edit.workbook.sheets[1]!, typed.row, typed.col)?.value === 777;
			expect(kept).toBe(ids[0] === 2);
			for (const p of [a, b]) {
				expect(getCell(p.edit.workbook.sheets[1]!, 20, 0)?.value).toBe('note');
				expect(pivotOutputMixed(report(p))).toBe(kept);
				expect(p.mixed.length > 0).toBe(kept);
			}
			expect(shown(a)).toEqual(shown(b));
			const xml = cacheXml(await saveXlsx(a.edit.workbook));
			expect(xml.includes('refreshOnLoad="1"')).toBe(kept);
			if (!kept) continue;
			a.edit.refreshPivotTable(1, NAME);
			sync(a, b);
			for (const p of [a, b]) expectDrawn(p, { '20:0': 'note' });
		}
	});

	it('leaves a report alone that lies over another one after the merge', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		b.edit.updatePivotTable(1, NAME, { columnField: 'Region', layout: 'tabular' });
		a.edit.createPivotTable(
			1,
			{ row: 0, col: 3 },
			{ source: 'Data!A1:C6', rowField: 'Region', valueField: 'Amount', name: 'Other' },
		);
		sync(a, b);
		const state = Y.encodeStateVector(a.doc);
		sync(a, b);
		expect(Y.encodeStateVector(a.doc)).toEqual(state);
		expect(shown(a)).toEqual(shown(b));
		for (const p of [a, b])
			expect(p.edit.workbook.sheets[1]!.pivotTables!.some(pivotOutputMixed)).toBe(true);
	});

	it('does not clear the same words typed where a report was moved from', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		a.edit.updatePivotTable(1, NAME, { destination: { row: 10, col: 0 } });
		a.edit.setCellInput(1, 1, 0, 'Fruit');
		sync(a, b);
		for (const p of [a, b]) expectDrawn(p, { '1:0': 'Fruit' });
	});

	it('gives the cells the number format of the definition that won', () => {
		for (const ids of [
			[1, 2],
			[2, 1],
		] as const) {
			const [a, b] = room(...ids) as [Peer, Peer];
			a.edit.updatePivotTable(1, NAME, { valueNumberFormat: '0.0%' });
			b.edit.updatePivotTable(1, NAME, { valueNumberFormat: '#,##0.00', columnField: 'Region' });
			sync(a, b);
			for (const p of [a, b]) {
				expectDrawn(p);
				const { start, end } = report(p).location;
				const formats = new Set<string>();
				for (let row = start.row + 2; row <= end.row; row++) {
					const cell = getCell(p.edit.workbook.sheets[1]!, row, start.col + 1);
					formats.add(styleAt(p.edit.workbook, cell?.styleId).numFmt);
				}
				expect([...formats]).toEqual([ids[0] === 2 ? '0.0%' : '#,##0.00']);
			}
		}
	});

	it('keeps a report one of them deleted while the other changed it whole', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		a.edit.deletePivotTable(1, NAME);
		b.edit.updatePivotTable(1, NAME, { columnField: 'Region' });
		sync(a, b);
		sync(a, b);
		for (const p of [a, b]) expectDrawn(p);
	});

	it('keeps timeline and slicer usable after both filtered at once', async () => {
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
		for (const ids of [
			[1, 2],
			[2, 1],
		] as const) {
			const a = peer(await loadXlsx(bytes), undefined, ids[0]);
			const b = peer(await loadXlsx(bytes), a, ids[1]);
			const name = a.edit.workbook.slicers!.timelineCaches[0]!.name;
			const slicer = a.edit.workbook.slicers!.caches[0]!.name;
			a.edit.setTimelineSelection(name, {
				start: '2025-02-01T00:00:00',
				end: '2025-02-28T00:00:00',
			});
			sync(a, b);
			b.edit.setTimelineSelection(name, null);
			a.edit.setSlicerSelection(slicer, [pivotValueKey('Fruit')]);
			sync(a, b);
			for (const p of [a, b]) {
				expectDrawn(p);
				const saved = await loadXlsx(await saveXlsx(p.edit.workbook));
				expect(saved.sheets[1]?.pivotTables).toHaveLength(1);
				expect(saved.slicers?.timelines).toHaveLength(1);
				expect(saved.slicers?.slicers).toHaveLength(1);
			}
		}
	});

	/** What the four cells of the freed area or the old place hold at a peer. */
	const at = (p: Peer, row: number, col: number) =>
		getCell(p.edit.workbook.sheets[1]!, row, col)?.value ?? null;

	it('keeps old numbers somebody typed back where the report was', () => {
		for (const ids of [
			[1, 2],
			[2, 1],
		] as const) {
			const [a, b] = room(...ids) as [Peer, Peer];
			const old = pivotGrid(report(a)).values;
			a.edit.updatePivotTable(1, NAME, { destination: { row: 10, col: 0 } });
			old.forEach((line, r) =>
				line.forEach((value, c) => a.edit.setCellInput(1, r, c, String(value))),
			);
			b.edit.updatePivotTable(1, NAME, { valueNumberFormat: '#,##0.00' });
			sync(a, b);
			for (const p of [a, b])
				old.forEach((line, r) => line.forEach((v, c) => expect(at(p, r, c)).toEqual(v)));
			expect(shown(a)).toEqual(shown(b));
		}
	});

	it('keeps what is typed in cells an undo has no claim to', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		b.edit.updatePivotTable(1, NAME, { columnField: 'Region' });
		b.edit.updatePivotTable(1, NAME, { columnField: '' });
		sync(a, b);
		const typed = [
			[1, 2, 'North'],
			[1, 3, 'West'],
			[1, 4, 'Grand Total'],
			[3, 3, 20],
		] as const;
		for (const [row, col, value] of typed) a.edit.setCellInput(1, row, col, String(value));
		sync(a, b);
		for (let n = 0; n < 2; n++) {
			b.room.undo();
			sync(a, b);
		}
		for (const p of [a, b])
			for (const [row, col, value] of typed) expect(at(p, row, col)).toBe(value);
	});

	it('keeps what is typed between an undo and its redo', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		b.edit.updatePivotTable(1, NAME, { columnField: 'Region' });
		sync(a, b);
		b.room.undo();
		sync(a, b);
		a.edit.setCellInput(1, 1, 2, 'North');
		sync(a, b);
		b.room.redo();
		sync(a, b);
		b.room.undo();
		sync(a, b);
		for (const p of [a, b]) {
			expect(at(p, 1, 2)).toBe('North');
			expectDrawn(p, { '1:2': 'North' });
		}
	});

	it('leaves a report with a random field alone while one person changes it', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		a.edit.updatePivotTable(1, NAME, {
			formulaFields: [{ name: 'Luck', formula: 'RAND()*Amount' }],
		});
		a.edit.updatePivotTable(1, NAME, { valueField: 'Luck' });
		sync(a, b);
		a.edit.updatePivotTable(1, NAME, { layout: 'tabular' });
		sync(a, b);
		expect(shown(b)).toEqual(shown(a));
		expect(a.mixed).toEqual([]);
		expect(b.mixed).toEqual([]);
		expect(b.changes.every((change) => change.kind === 'remote')).toBe(true);
	});

	it('settles when many definitions lose in one sync, and says when it looks no further', () => {
		const peers = room(20, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10);
		peers.forEach((p, n) => {
			// Many of one person count once: the last one stands for them.
			for (let i = 0; i < 3; i++)
				p.edit.updatePivotTable(1, NAME, { valueCaption: `Sum ${n} ${i}` });
		});
		const [first, ...rest] = peers as [Peer, ...Peer[]];
		const all = Y.mergeUpdates(rest.map((p) => Y.encodeStateAsUpdate(p.doc)));
		Y.applyUpdate(first.doc, all);
		expect(first.errors).toEqual([]);
		expect(pivotOutputMixed(report(first))).toBe(true);
		sync(...peers);
		for (const p of peers) expect(shown(p)).toEqual(shown(first));
	});

	it('does not trade writes with a peer that lays the report out differently', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		const summary = (p: Peer) =>
			[...p.doc.getMap<Y.Map<Y.Map<unknown>>>('xlsx:sheets').values()].find(
				(sheet) => sheet.get('props')?.get('name') === 'Summary',
			)!;
		b.edit.updatePivotTable(1, NAME, { columnField: 'Region' });
		// What another release would have drawn in one cell.
		b.doc.transact(() => summary(b).get('cells')!.set('B3', { v: 12345, t: 'n' }));
		sync(a, b);
		a.edit.updatePivotTable(1, NAME, { layout: 'tabular' });
		b.edit.updatePivotTable(1, NAME, { layout: 'outline' });
		b.doc.transact(() => summary(b).get('cells')!.set('B3', { v: 54321, t: 'n' }));
		sync(a, b);
		const state = Y.encodeStateVector(a.doc);
		for (let n = 0; n < 3; n++) sync(a, b);
		expect(Y.encodeStateVector(a.doc)).toEqual(state);
		expect(shown(a)).toEqual(shown(b));
	});

	it('sends the cells of a refresh after a clash, though they look the same', () => {
		for (const ids of [
			[1, 2],
			[2, 1],
		] as const) {
			const [a, b] = room(...ids) as [Peer, Peer];
			clash(a, b);
			sync(a, b);
			b.edit.refreshPivotTable(1, NAME);
			sync(a, b);
			for (const p of [a, b]) {
				expectDrawn(p);
				// What a release that draws nothing itself, or a host that only reads the room, gets.
				const read = readSharedWorkbook(p.doc).sheets[1]!;
				const values: Record<string, unknown> = {};
				forEachCell(read, (cell, row, col) => {
					if (cell.value !== null) values[`${row}:${col}`] = cell.value;
				});
				expect(values).toEqual(shown(p));
			}
		}
	});

	it('does not let formatting win over a layout change made at the same moment', () => {
		const [a, b] = room(2, 1) as [Peer, Peer];
		a.edit.batch('Format', () => {
			a.edit.applyStyle(1, [{ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }], {
				font: { bold: true },
			});
			a.edit.setCellInput(1, 20, 0, 'note');
		});
		b.edit.updatePivotTable(1, NAME, { columnField: 'Region', layout: 'tabular' });
		sync(a, b);
		for (const p of [a, b]) {
			expect(report(p).columnField).toBe('Region');
			expect(at(p, 20, 0)).toBe('note');
			// The formatted cells cannot be told from content, so they stay and the report says so.
			const values = pivotGrid(report(p)).values;
			const whole = values.every((line, r) => line.every((v, c) => at(p, r, c) === v));
			expect(pivotOutputMixed(report(p))).toBe(!whole);
		}
		expect(shown(a)).toEqual(shown(b));
	});

	it('agrees with a viewer who merged before the people who write', () => {
		for (const ids of [
			[1, 2],
			[2, 1],
		] as const) {
			const [a, b] = room(...ids) as [Peer, Peer];
			const viewer = peer(createWorkbook(), a, 9, false);
			clash(a, b);
			send(b, viewer);
			send(a, viewer);
			expectDrawn(viewer);
			sync(a, b);
			send(a, viewer);
			send(b, viewer);
			a.edit.refreshPivotTable(1, NAME);
			sync(a, b);
			send(a, viewer);
			for (const p of [a, b, viewer]) expectDrawn(p);
			expect(shown(viewer)).toEqual(shown(a));
			expect(viewer.doc.store.clients.has(9)).toBe(false);
		}
	});

	it('keeps what was typed while the write gate was closed', () => {
		for (const ids of [
			[1, 2],
			[2, 1],
		] as const) {
			const [a, b] = room(...ids) as [Peer, Peer];
			const old = pivotGrid(report(a)).values;
			a.gate(false);
			a.edit.updatePivotTable(1, NAME, { destination: { row: 10, col: 0 } });
			old.forEach((line, r) =>
				line.forEach((value, c) => a.edit.setCellInput(1, r, c, String(value))),
			);
			b.edit.updatePivotTable(1, NAME, { valueNumberFormat: '#,##0.00' });
			a.gate(true);
			sync(a, b);
			for (const p of [a, b])
				old.forEach((line, r) => line.forEach((value, c) => expect(at(p, r, c)).toEqual(value)));
			expect(shown(a)).toEqual(shown(b));
		}
	});

	it('leaves the report unmarked for a copy of old numbers beside it', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		const old = pivotGrid(report(b)).values;
		// One step, so its redo brings the copy back together with the move away from it.
		b.edit.batch('Move and copy', () => {
			b.edit.updatePivotTable(1, NAME, { destination: { row: 10, col: 0 } });
			old.forEach((line, r) =>
				line.forEach((value, c) => b.edit.setCellInput(1, r, c, String(value))),
			);
		});
		b.room.undo();
		b.room.redo();
		sync(a, b);
		for (const p of [a, b])
			old.forEach((line, r) => line.forEach((value, c) => expect(at(p, r, c)).toEqual(value)));
		for (const p of [a, b]) expect(pivotOutputMixed(report(p))).toBe(false);
	});

	it('sees a cell of somebody else when a missing one keeps the count right', () => {
		const [a, b] = room(2, 1) as [Peer, Peer];
		b.edit.updatePivotTable(1, NAME, { columnField: 'Region', layout: 'tabular' });
		const cells = pivotGrid(report(b)).values.flatMap((line, r) =>
			line.map((value, c) => ({ address: formatAddress({ row: r, col: c }), value, r, c })),
		);
		// Beside the report A still sees, so A can type there; A has it before B's report arrives.
		const blank = cells.find(({ value, r, c }) => value === null && r > 1 && c > 1)!;
		a.edit.setCellInput(1, blank.r, blank.c, 'mine');
		const filled = cells.find(({ value }) => typeof value === 'number')!;
		const sheet = [...b.doc.getMap<Y.Map<Y.Map<unknown>>>('xlsx:sheets').values()].find(
			(map) => map.get('props')?.get('name') === 'Summary',
		)!;
		b.doc.transact(() => sheet.get('cells')!.delete(filled.address));
		sync(a, b);
		for (const p of [a, b]) {
			expect(at(p, blank.r, blank.c)).toBe('mine');
			expect(at(p, filled.r, filled.c)).toBe(filled.value);
			expect(pivotOutputMixed(report(p))).toBe(true);
		}
	});

	it('stays marked for everybody when a row inserted above moves what somebody typed in it', () => {
		// The higher id wins the cell both wrote, so what was typed is inside the moved report.
		const [a, b] = room(2, 1) as [Peer, Peer];
		a.edit.setCellInput(1, 12, 0, 'mine');
		b.edit.updatePivotTable(1, NAME, { destination: { row: 10, col: 0 } });
		sync(a, b);
		expect(pivotOutputMixed(report(a))).toBe(true);
		a.edit.insertRows(1, 8, 1);
		const late = peer(createWorkbook(), a, 5);
		sync(a, b, late);
		for (const p of [a, b, late]) {
			expect(at(p, 13, 0)).toBe('mine');
			expect(pivotOutputMixed(report(p))).toBe(true);
		}
		a.edit.refreshPivotTable(1, NAME);
		sync(a, b, late);
		for (const p of [a, b, late]) expectDrawn(p);
	});

	it('does not walk a location as large as the sheet', () => {
		const [a, b] = room(1, 2) as [Peer, Peer];
		const map = a.doc.getMap<{ i: number; d: Record<string, unknown> }>('xlsx:pivots');
		const [key, entry] = [...map.entries()][0]!;
		const location = { start: { row: 0, col: 0 }, end: { row: 1_048_575, col: 16_383 } };
		map.set(key, { ...entry, d: { ...entry.d, location } });
		b.edit.updatePivotTable(1, NAME, { valueCaption: 'Total' });
		b.edit.setCellInput(1, 20, 5, 'mine');
		const start = performance.now();
		send(a, b);
		expect(performance.now() - start).toBeLessThan(5000);
		expectDrawn(b, { '20:5': 'mine' });
	});
});
