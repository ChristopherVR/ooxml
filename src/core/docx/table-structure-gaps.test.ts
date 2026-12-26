// Structure edits that leave rows short of the grid (gridBefore, gridAfter), against what Word 16
// saved for the same edits through COM (the ribbon button Insert Right, Rows.Add, Cell.Delete with
// wdDeleteCellsShiftLeft, Selection.InsertCells wdInsertCellsShiftRight, Columns(n).Delete
// through a merged cell, Selection.Cells.DistributeWidth).
import { describe, expect, it } from 'vitest';
import type { Table, TableCell } from './model';
import { tableGrid } from './table-grid';
import { deleteColumns, deleteRow, insertColumn, insertRow } from './table-structure';
import type { IdFactory } from './table-structure-cells';
import { distributeRowCells } from './table-structure-distribute';
import { deleteCellsShiftLeft, insertCellsShiftRight } from './table-structure-shift';
import { twips } from './units';

let serial = 0;
const newId: IdFactory = () => `n${++serial}`;
const cell = (text: string, span = 1): TableCell => ({
	paragraphs: [{ type: 'paragraph', id: `p${++serial}`, runs: [{ text }] }],
	widthTwips: twips(2000 * span),
	...(span > 1 ? { gridSpan: span } : {}),
});
const grid = () => [2000, 2000, 2000].map(twips);
/** Word's `gridbefore` probe: row 2 starts one column in, row 3 stops one column short. */
const offsets = (): Table => ({
	type: 'table',
	id: 't',
	grid: grid(),
	rows: [
		[cell('r1c1'), cell('r1c2'), cell('r1c3')],
		[cell('r2c2'), cell('r2c3')],
		[cell('r3c1'), cell('r3c2')],
	],
	rowProperties: [
		{},
		{ gridBefore: 1, widthBeforeTwips: twips(2000) },
		{ gridAfter: 1, widthAfterTwips: twips(2000) },
	],
});
const plain = (): Table => ({
	type: 'table',
	id: 't',
	grid: grid(),
	rows: [1, 2, 3].map((r) => [1, 2, 3].map((c) => cell(`r${r}c${c}`))),
});
/** Word's `span` probe: the first two cells of row 1 merged. */
const spanned = (): Table => {
	const table = plain();
	table.rows[0] = [cell('r1c1', 2), cell('r1c3')];
	return table;
};
const texts = (table: Table | undefined) =>
	table?.rows.map((row) =>
		row.map((c) => c.paragraphs.map((p) => p.runs.map((run) => run.text).join('')).join('/')),
	);
const gaps = (table: Table | undefined) =>
	table?.rows.map((_, r) => {
		const entry = table.rowProperties?.[r];
		return [entry?.gridBefore ?? 0, entry?.gridAfter ?? 0];
	});

describe('rows short of the grid', () => {
	it('inserts a column right of grid column 2 and keeps each row on its columns', () => {
		const next = insertColumn(offsets(), 1, 'right', newId);
		expect(texts(next)).toEqual([
			['r1c1', 'r1c2', '', 'r1c3'],
			['r2c2', '', 'r2c3'],
			['r3c1', 'r3c2', ''],
		]);
		expect(gaps(next)).toEqual([
			[0, 0],
			[1, 0],
			[0, 1],
		]);
		expect(next?.grid?.map(Number)).toEqual([2000, 2000, 2000, 2000]);
		expect(tableGrid(next!)).toBeDefined();
	});

	it('puts the cell of a new column after the columns a row leaves empty', () => {
		// Inserted left of grid column 1, which row 2 leaves empty.
		const next = insertColumn(offsets(), 0, 'left', newId);
		expect(texts(next)?.[1]).toEqual(['', 'r2c2', 'r2c3']);
		expect(gaps(next)?.[1]).toEqual([1, 0]);
		expect(next?.rowProperties?.[1]?.widthBeforeTwips).toBe(2000);
	});

	it('deletes the column a row leaves empty by narrowing its gap', () => {
		const next = deleteColumns(offsets(), 0, 0);
		expect(texts(next)).toEqual([['r1c2', 'r1c3'], ['r2c2', 'r2c3'], ['r3c2']]);
		expect(gaps(next)).toEqual([
			[0, 0],
			[0, 0],
			[0, 1],
		]);
	});

	it('copies the offsets of the row a new row is made from (Word: Rows.Add below row 2 and 3)', () => {
		const below2 = insertRow(offsets(), 1, 'below', newId);
		expect(texts(below2)?.[2]).toEqual(['', '']);
		expect(gaps(below2)?.[2]).toEqual([1, 0]);
		const below3 = insertRow(offsets(), 2, 'below', newId);
		expect(texts(below3)?.[3]).toEqual(['', '']);
		expect(gaps(below3)?.[3]).toEqual([0, 1]);
		expect(deleteRow(offsets(), 0)?.rows).toHaveLength(2);
	});
});

describe('deleting a column through a merged cell (Word: Columns(n).Delete)', () => {
	it('deletes the whole merged cell and ends its row short', () => {
		const next = deleteColumns(spanned(), 0, 0);
		expect(texts(next)).toEqual([['r1c3'], ['r2c2', 'r2c3'], ['r3c2', 'r3c3']]);
		expect(gaps(next)).toEqual([
			[0, 1],
			[0, 0],
			[0, 0],
		]);
		expect(next?.rowProperties?.[0]?.widthAfterTwips).toBe(2000);
		expect(next?.grid?.map(Number)).toEqual([2000, 2000]);
	});

	it('deletes both columns of the merged cell when it is the selection', () => {
		expect(texts(deleteColumns(spanned(), 0, 1))).toEqual([['r1c3'], ['r2c3'], ['r3c3']]);
	});
});

describe('Shift cells left and right', () => {
	const r2c2 = { firstRow: 1, lastRow: 1, firstCol: 1, lastCol: 1 };

	it('Delete Cells, Shift cells left: the row closes up and ends short', () => {
		for (const table of [plain(), spanned()]) {
			const next = deleteCellsShiftLeft(table, r2c2);
			expect(texts(next)?.[1]).toEqual(['r2c1', 'r2c3']);
			expect(gaps(next)?.[1]).toEqual([0, 1]);
			expect(next?.rowProperties?.[1]?.widthAfterTwips).toBe(2000);
			expect(next?.grid).toHaveLength(3);
		}
	});

	it('Insert Cells, Shift cells right: the grid grows and the other rows end short', () => {
		const next = insertCellsShiftRight(plain(), r2c2, newId);
		expect(texts(next)).toEqual([
			['r1c1', 'r1c2', 'r1c3'],
			['r2c1', '', 'r2c2', 'r2c3'],
			['r3c1', 'r3c2', 'r3c3'],
		]);
		expect(gaps(next)).toEqual([
			[0, 1],
			[0, 0],
			[0, 1],
		]);
		expect(next?.grid?.map(Number)).toEqual([2000, 2000, 2000, 2000]);
		expect(tableGrid(next!)).toBeDefined();
	});

	it('refuses a vertical merge in the selected rows', () => {
		const table = plain();
		table.rows[1]![1]!.verticalMerge = 'restart';
		table.rows[2]![1]!.verticalMerge = 'continue';
		expect(deleteCellsShiftLeft(table, r2c2)).toBeUndefined();
	});
});

describe('Distribute Columns on a table with merged cells', () => {
	it("evens each row's cells and rebuilds the grid (Word: Cells.DistributeWidth)", () => {
		const next = distributeRowCells(spanned(), {
			firstRow: 0,
			lastRow: 2,
			firstCol: 0,
			lastCol: 2,
		});
		expect(next?.grid?.map(Number)).toEqual([2000, 1000, 1000, 2000]);
		expect(next?.rows.map((row) => row.map((c) => [c.gridSpan ?? 1, c.widthTwips]))).toEqual([
			[
				[2, 3000],
				[2, 3000],
			],
			[
				[1, 2000],
				[2, 2000],
				[1, 2000],
			],
			[
				[1, 2000],
				[2, 2000],
				[1, 2000],
			],
		]);
	});

	it('refuses when a vertical merge would no longer line up', () => {
		const table = spanned();
		table.rows[1]![0]!.verticalMerge = 'restart';
		table.rows[2]![0]!.verticalMerge = 'continue';
		// Only row 2 is evened: its first cell stays 2000 wide, so the merge still lines up.
		expect(
			distributeRowCells(table, { firstRow: 1, lastRow: 2, firstCol: 0, lastCol: 2 }),
		).toBeDefined();
		const merged = spanned();
		merged.rows[0]![0]!.verticalMerge = 'restart';
		merged.rows[1] = [cell('', 2), cell('r2c3')];
		merged.rows[1][0]!.verticalMerge = 'continue';
		merged.rows[1][0]!.widthTwips = twips(4000);
		expect(
			distributeRowCells(merged, { firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 2 }),
		).toBeUndefined();
	});
});
