// Deleting a table's totals row turns the totals row off and leaves every data value in place,
// live and after a save and reload. Keeping `totalsRow` shrank the table onto its last data row, so
// the live workbook still showed the data but the next save wrote the totals formulas over that
// row. Expected values are worked out by hand from the fixture (Qty 1, 2, 3; Price 10, 30, 60).
import { describe, expect, it } from 'vitest';
import type { CellRange } from '../address';
import { getCell } from '../cells';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';
import type { EditSession } from './types';

const R = (r0: number, c0: number, r1: number, c1: number): CellRange => ({
	start: { row: r0, col: c0 },
	end: { row: r1, col: c1 },
});
const TOTALS = 4; // header row 0, data rows 1-3, totals row 4 (A5:C5)

/** Name / Qty / Price with three data rows and a totals row summing Qty and Price; SUM on Report. */
function setup(): { wb: Workbook; s: EditSession } {
	const wb = createWorkbook({ sheets: ['S', 'Report'] });
	const s = createEditSession(wb, { historyLimit: 20, autoRowHeight: false, recalc: true });
	s.setRangeValues(0, { row: 0, col: 0 }, [
		['Name', 'Qty', 'Price'],
		['a', 1, 10],
		['b', 2, 30],
		['c', 3, 60],
	]);
	s.createTable(0, R(0, 0, 3, 2), true);
	s.updateTable(0, 0, { totalsRow: true });
	const columns = structuredClone(wb.sheets[0]!.tables[0]!.columns);
	columns[1]!.totalsRowFunction = 'sum';
	s.updateTable(0, 0, { columns });
	s.setCellInput(1, 0, 0, '=SUM(Table1[Price])');
	return { wb, s };
}

/** The table's flags and range, the cells of rows 0-5 (values and formulas) and the SUM. */
function observe(wb: Workbook) {
	const sheet = wb.sheets[0]!;
	const table = sheet.tables[0]!;
	return {
		headerRow: table.headerRow,
		totalsRow: table.totalsRow,
		range: table.range,
		cells: Array.from({ length: 6 }, (_, r) =>
			[0, 1, 2].map((c) => {
				const cell = getCell(sheet, r, c);
				return cell ? { value: cell.value, formula: cell.formula } : undefined;
			}),
		),
		sum: getCell(wb.sheets[1]!, 0, 0)?.value,
	};
}

const values = (seen: ReturnType<typeof observe>) =>
	seen.cells.map((row) => row.map((cell) => cell?.value ?? null));

/** The workbook a save and load gives back, recalculated by its first edit. */
async function reload(wb: Workbook): Promise<Workbook> {
	const back = await loadXlsx(await saveXlsx(wb));
	const s = createEditSession(back, { historyLimit: 0, autoRowHeight: false, recalc: true });
	s.setCellInput(0, 40, 20, '1');
	s.setCellInput(0, 40, 20, '');
	return back;
}

const DATA = [
	['Name', 'Qty', 'Price'],
	['a', 1, 10],
	['b', 2, 30],
	['c', 3, 60],
];
const EMPTY = [null, null, null];

describe('deleting a table totals row', () => {
	it('baseline: the totals row sums Qty and Price, the same after a reload', async () => {
		const { wb } = setup();
		const live = observe(wb);
		expect(live.totalsRow).toBe(true);
		expect(values(live)[TOTALS]).toEqual(['Total', 6, 100]);
		expect(observe(await reload(wb))).toEqual(live);
	});

	it('a row delete over the totals row turns it off and keeps the last data row', async () => {
		const { wb, s } = setup();
		s.deleteRows(0, TOTALS, 1);
		const live = observe(wb);
		expect(live.totalsRow).toBe(false);
		expect(live.headerRow).toBe(true);
		expect(live.range).toEqual(R(0, 0, 3, 2));
		expect(values(live)).toEqual([...DATA, EMPTY, EMPTY]);
		expect(live.sum).toBe(100);
		expect(observe(await reload(wb))).toEqual(live);
	});

	it('a row delete over the last data row and the totals row keeps the other rows', async () => {
		const { wb, s } = setup();
		s.deleteRows(0, 3, 2);
		const live = observe(wb);
		expect(live.totalsRow).toBe(false);
		expect(live.range).toEqual(R(0, 0, 2, 2));
		expect(values(live)).toEqual([...DATA.slice(0, 3), EMPTY, EMPTY, EMPTY]);
		expect(live.sum).toBe(40);
		expect(observe(await reload(wb))).toEqual(live);
	});

	it('deleting the totals cells across the table, shifting up, turns it off', async () => {
		const { wb, s } = setup();
		s.deleteCellsShift(0, R(TOTALS, 0, TOTALS, 2), 'up');
		const live = observe(wb);
		expect(live.totalsRow).toBe(false);
		expect(live.range).toEqual(R(0, 0, 3, 2));
		expect(values(live).slice(0, 4)).toEqual(DATA);
		expect(live.sum).toBe(100);
		expect(observe(await reload(wb))).toEqual(live);
	});

	it('a row delete inside the data keeps the totals row and its sums', async () => {
		const { wb, s } = setup();
		s.deleteRows(0, 2, 1);
		const live = observe(wb);
		expect(live.totalsRow).toBe(true);
		expect(live.range).toEqual(R(0, 0, 3, 2));
		expect(values(live).slice(0, 4)).toEqual([DATA[0], DATA[1], DATA[3], ['Total', 4, 70]]);
		expect(live.cells[3]![2]!.formula).toBe('SUBTOTAL(109,Table1[Price])');
		expect(observe(await reload(wb))).toEqual(live);
	});

	it('a row delete below the table leaves the totals row alone', async () => {
		const { wb, s } = setup();
		s.deleteRows(0, 5, 1);
		const live = observe(wb);
		expect(live.totalsRow).toBe(true);
		expect(values(live)[TOTALS]).toEqual(['Total', 6, 100]);
		expect(observe(await reload(wb))).toEqual(live);
	});

	it('a custom total is dropped with its deleted cell, and switching the row back on is built-in', async () => {
		const { wb, s } = setup();
		const columns = structuredClone(wb.sheets[0]!.tables[0]!.columns);
		columns[2]!.totalsRowFunction = 'custom';
		s.updateTable(0, 0, { columns });
		s.setCellInput(0, TOTALS, 2, '=MAX(Table1[Price])');
		expect(wb.sheets[0]!.tables[0]!.columns[2]!.totalsRowFunction).toBe('custom');
		s.deleteRows(0, TOTALS, 1);
		expect(wb.sheets[0]!.tables[0]!.columns[2]!.totalsRowFunction).toBeUndefined();
		s.updateTable(0, 0, { totalsRow: true });
		const live = observe(wb);
		expect(live.totalsRow).toBe(true);
		expect(values(live)[TOTALS]).toEqual(['Total', 6, null]);
		expect(observe(await reload(wb))).toEqual(live);
	});

	it('undo gives the totals row back and redo takes it away again', async () => {
		const { wb, s } = setup();
		const before = observe(wb);
		s.deleteRows(0, TOTALS, 1);
		const deleted = observe(wb);
		expect(s.undo()).toBe(true);
		expect(observe(wb)).toEqual(before);
		expect(observe(await reload(wb))).toEqual(before);
		expect(s.redo()).toBe(true);
		expect(observe(wb)).toEqual(deleted);
		expect(observe(await reload(wb))).toEqual(deleted);
	});
});
