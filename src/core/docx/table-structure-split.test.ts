// Split Cells counts that rebuild the grid; the results Word 16 recorded are in
// table-structure.test.ts (split-hmerge-3, split-vmerge).
import { describe, expect, it } from 'vitest';
import type { Table, TableCell } from './model';
import { tableGrid } from './table-grid';
import type { IdFactory } from './table-structure-cells';
import { splitCell } from './table-structure-split';
import { twips } from './units';

let serial = 0;
const newId: IdFactory = () => `new-${++serial}`;
const cell = (text: string, extra: Partial<TableCell> = {}): TableCell => ({
	paragraphs: [{ type: 'paragraph', id: `p${++serial}`, runs: [{ text }] }],
	...extra,
});
const spans = (table: Table | undefined) =>
	table?.rows.map((row) => row.map((c) => `${c.gridSpan ?? 1}${c.verticalMerge?.[0] ?? ''}`));

/** A cell over three columns above three cells. */
const wide = (): Table => ({
	type: 'table',
	id: 't',
	grid: [twips(1000), twips(2000), twips(3000)],
	rows: [
		[cell('wide', { gridSpan: 3, widthTwips: twips(6000) })],
		[cell('a'), cell('b'), cell('c')],
	],
});

describe('Split Cells into a count that rebuilds the grid', () => {
	it('splits a cell over three columns into two even ones', () => {
		const result = splitCell(wide(), 0, 0, 1, 2, newId);
		// The even edge is at 3000, where the second column already ends.
		expect(result?.grid).toEqual([1000, 2000, 3000]);
		expect(spans(result)).toEqual([
			['2', '1'],
			['1', '1', '1'],
		]);
		expect(result?.rows[0]?.map((c) => c.widthTwips)).toEqual([3000, 3000]);
	});

	it('splits it into five and widens the cells below', () => {
		const result = splitCell(wide(), 0, 0, 1, 5, newId);
		expect(result?.rows[0]?.map((c) => c.widthTwips)).toEqual([1200, 1200, 1200, 1200, 1200]);
		expect(result?.grid?.reduce((total, width) => total + width, 0)).toBe(6000);
		expect(tableGrid(result!)).toBeDefined();
	});

	it('takes the existing line when an even edge falls beside it', () => {
		const table = wide();
		table.grid = [twips(1505), twips(1495), twips(3000)];
		const result = splitCell(table, 0, 0, 1, 4, newId);
		expect(result?.grid).toEqual([1505, 1495, 1500, 1500]);
	});

	it('splits into columns and rows at once', () => {
		const result = splitCell(wide(), 0, 0, 2, 2, newId);
		expect(spans(result)).toEqual([
			['2', '1'],
			['2', '1'],
			['1', '1', '1'],
		]);
	});

	it('splits a vertical merge into columns that stay merged, and into a divisor of its rows', () => {
		const table: Table = {
			type: 'table',
			id: 't',
			grid: [twips(2000), twips(2000)],
			rows: Array.from({ length: 4 }, (_, r) => [
				cell('', { verticalMerge: r ? 'continue' : 'restart' }),
				cell(`r${r}`),
			]),
		};
		expect(spans(splitCell(table, 0, 0, 1, 2, newId))).toEqual([
			['1r', '1r', '1'],
			['1c', '1c', '1'],
			['1c', '1c', '1'],
			['1c', '1c', '1'],
		]);
		expect(spans(splitCell(table, 0, 0, 2, 1, newId))?.map((row) => row[0])).toEqual([
			'1r',
			'1c',
			'1r',
			'1c',
		]);
		expect(splitCell(table, 0, 0, 3, 1, newId)).toBeUndefined();
	});

	it('refuses more cells than the width holds and counts past the limit of the dialog', () => {
		const table = wide();
		table.grid = [twips(20), twips(20), twips(20)];
		expect(splitCell(table, 0, 0, 1, 5, newId)).toBeUndefined();
		expect(splitCell(wide(), 0, 0, 1, 64, newId)).toBeUndefined();
	});

	it('refuses a split that takes the table past 63 columns', () => {
		const table: Table = {
			type: 'table',
			id: 't',
			grid: Array.from({ length: 62 }, () => twips(1000)),
			rows: [Array.from({ length: 62 }, (_, i) => cell(`c${i}`))],
		};
		expect(tableGrid(splitCell(table, 0, 0, 1, 2, newId)!)?.columns).toBe(63);
		expect(splitCell(table, 0, 0, 1, 3, newId)).toBeUndefined();
	});
});
