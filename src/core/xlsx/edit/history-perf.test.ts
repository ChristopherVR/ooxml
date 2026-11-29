// Undo history must record what an edit changes, not copy the sheet or the workbook per step.
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { putCell } from '../cells';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { setComment } from './annotations';
import { setCellInput } from './cell-values';
import { filterColumn, setAutoFilter } from './filter';
import { setSheetProtection } from './protection';
import { createEditSession } from './session';
import { addSheet, moveSheet, setTabColor } from './sheets';
import { insertRows } from './structure';
import { testContext } from './test-context';
import { setFreeze } from './view';

function bigWorkbook(rows: number): Workbook {
	const wb = createWorkbook({ sheets: ['A', 'B'] });
	for (const sheet of wb.sheets)
		for (let r = 0; r < rows; r++)
			for (let c = 0; c < 10; c++) putCell(sheet, r, c, { value: r * c });
	return wb;
}

/** Cells held by a step's snapshots (the memory an undo step keeps alive). */
function recordedCells(entries: { before: object; after: object }[]): number {
	let n = 0;
	for (const e of entries)
		for (const snap of [e.before, e.after] as {
			kind: string;
			cells?: unknown[];
			data?: { formulas?: unknown[]; rows?: Map<number, Map<number, unknown>> };
		}[]) {
			n += snap.cells?.length ?? 0;
			n += snap.data?.formulas?.length ?? 0;
			for (const cells of snap.data?.rows?.values() ?? []) n += cells.size;
		}
	return n;
}

describe('undo history size and speed on large sheets', () => {
	it('20 table header edits on a 50k x 10 sheet take under three seconds and record a cell each', () => {
		const wb = bigWorkbook(50_000);
		const s = createEditSession(wb, { recalc: false, autoRowHeight: false });
		s.createTable(
			0,
			parseRange('A1:J100') ?? { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
			true,
		);
		const start = performance.now();
		for (let i = 0; i < 20; i++) s.setCellInput(0, 0, 0, `Head${i}`);
		// A regression copies the sheet per step (tens of seconds); the margin keeps a busy shared runner green.
		expect(performance.now() - start).toBeLessThan(3000);
		const ctx = testContext(wb);
		setCellInput(ctx, 0, 0, 0, 'Next');
		expect(recordedCells(ctx.steps[0]?.entries ?? [])).toBe(2);
		ctx.undo();
		for (let i = 0; i < 20; i++) s.undo();
		expect(wb.sheets[0]?.tables[0]?.columns[0]?.name).toBe('0');
	});

	it('10 row inserts on a 500k-cell sheet take under five seconds and copy no moved cells', () => {
		const wb = bigWorkbook(50_000);
		const s = createEditSession(wb, { recalc: false, autoRowHeight: false });
		const start = performance.now();
		for (let i = 0; i < 10; i++) s.insertRows(1, 0, 1);
		// A regression copies every moved cell (tens of seconds); the margin keeps a busy shared runner green.
		expect(performance.now() - start).toBeLessThan(5000);
		const ctx = testContext(wb);
		insertRows(ctx, 1, 0, 1);
		// Only the inserted (empty) row's cells could be recorded; the 500k moved cells are not.
		expect(recordedCells(ctx.steps[0]?.entries ?? [])).toBeLessThanOrEqual(10);
		ctx.undo();
		for (let i = 0; i < 10; i++) s.undo();
		expect(wb.sheets[1]?.rows.get(49_999)?.get(9)?.value).toBe(49_999 * 9);
		expect(wb.sheets[1]?.rows.get(50_000)).toBeUndefined();
	});

	it('non-cell edits (freeze, comment, filter, sheet list, protection) record zero cells', () => {
		const wb = bigWorkbook(5_000);
		const ctx = testContext(wb);

		setFreeze(ctx, 0, { rows: 1, cols: 1 });
		setComment(ctx, 0, { row: 0, col: 0 }, 'Note', 'Author');
		setAutoFilter(ctx, 0, { start: { row: 0, col: 0 }, end: { row: 10, col: 2 } });
		filterColumn(ctx, 0, 0, ['0']);
		setTabColor(ctx, 0, { rgb: 'FF0000' });
		setSheetProtection(ctx, 0, { sheet: true });
		addSheet(ctx, 'Extra');
		moveSheet(ctx, 2, 0);

		for (const step of ctx.steps) {
			expect(recordedCells(step.entries)).toBe(0);
			// Ensure no snapshot holds a full sheet or workbook clone.
			for (const entry of step.entries) {
				expect(entry.before.kind).not.toBe('sheet');
				expect(entry.before.kind).not.toBe('workbook');
			}
		}

		// Undo every step and verify original state is restored.
		while (ctx.steps.length) ctx.undo();
		expect(wb.sheets.map((s) => s.name)).toEqual(['A', 'B']);
		expect(wb.sheets[0]?.view.freeze).toBeUndefined();
		expect(wb.sheets[0]?.comments).toEqual([]);
		expect(wb.sheets[0]?.autoFilter).toBeUndefined();
		expect(wb.sheets[0]?.tabColor).toBeUndefined();
		expect(wb.sheets[0]?.protection).toBeUndefined();
	});
});
