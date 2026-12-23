import { describe, expect, it } from 'vitest';

import type { PptxTableCell, TablePptxElement } from '../../core/types';
import { mergeTableCells, resizeTableCell, splitTableCell, type TableEdit } from './table-split';

const table = (rows: string[][], columnWidths?: number[]): TablePptxElement => ({
	type: 'table',
	id: 't',
	x: 0,
	y: 0,
	width: 600,
	height: rows.length * 40,
	tableData: {
		columnWidths: columnWidths ?? rows[0]!.map(() => 1 / rows[0]!.length),
		rows: rows.map((cells) => ({ height: 40, cells: cells.map((text) => ({ text })) })),
	},
});
const letters = () =>
	table([
		['a', 'b', 'c'],
		['d', 'e', 'f'],
		['g', 'h', 'i'],
	]);
const changed = (edit: TableEdit): TablePptxElement => {
	if (typeof edit === 'string') throw new Error(edit);
	return edit;
};
/** `text`, then rows x columns when merged; `<`, `^` and `+` are covered cells. */
const shown = ({ text, rowSpan = 1, gridSpan = 1, hMerge, vMerge }: PptxTableCell) =>
	hMerge && vMerge
		? '+'
		: hMerge
			? '<'
			: vMerge
				? '^'
				: `${(text || '.').replaceAll('\n', '/')}${rowSpan > 1 || gridSpan > 1 ? ` ${rowSpan}x${gridSpan}` : ''}`;
const grid = (edit: TableEdit) =>
	changed(edit).tableData!.rows.map(({ cells }) => cells.map(shown).join('|'));
const widths = (edit: TableEdit) =>
	changed(edit).tableData!.columnWidths.map((width) => Math.round(width * 1000));

describe('mergeTableCells', () => {
	it('keeps the text of every cell of the area', () => {
		const merged = changed(mergeTableCells(letters(), 0, 0, 2, 2));
		expect(grid(merged)).toEqual(['a/b/d/e 2x2|<|c', '^|+|f', 'g|h|i']);
		expect(merged.tableData?.rows[0]?.cells[0]?.paragraphs).toHaveLength(4);
	});

	it('takes in cells that are merged already, but does not cut through one', () => {
		const first = changed(mergeTableCells(letters(), 0, 0, 1, 2));
		expect(grid(mergeTableCells(first, 0, 0, 2, 3))).toEqual([
			'a/b/c/d/e/f 2x3|<|<',
			'^|+|+',
			'g|h|i',
		]);
		expect(mergeTableCells(first, 0, 1, 2, 1)).toMatch('cuts through a merged cell');
		expect(mergeTableCells(first, 0, 0, 2, 1)).toMatch('cuts through a merged cell');
		expect(mergeTableCells(first, 0, 0, 1, 2)).toBe(first);
	});

	it('refuses an area outside the table', () => {
		expect(mergeTableCells(letters(), 2, 0, 2, 1)).toMatch('3 rows and 3 columns');
	});
});

describe('resizeTableCell', () => {
	it('grows, shrinks and takes apart a merged cell', () => {
		const wide = changed(resizeTableCell(letters(), 1, 1, 1, 2));
		expect(grid(wide)).toEqual(['a|b|c', 'd|e/f 1x2|<', 'g|h|i']);
		const tall = changed(resizeTableCell(wide, 1, 1, 2, 1));
		expect(grid(tall)).toEqual(['a|b|c', 'd|e/f/h 2x1|.', 'g|^|i']);
		expect(grid(resizeTableCell(tall, 1, 1, 1, 1))).toEqual(['a|b|c', 'd|e/f/h|.', 'g|.|i']);
	});

	it('refuses a covered position', () => {
		const merged = changed(mergeTableCells(letters(), 0, 0, 1, 2));
		expect(resizeTableCell(merged, 0, 1, 1, 1)).toMatch('no cell');
		expect(splitTableCell(merged, 0, 1, 2, 2)).toMatch('no cell');
	});
});

describe('splitTableCell', () => {
	it('adds grid lines the other cells span', () => {
		const split = changed(splitTableCell(letters(), 1, 1, 2, 2));
		expect(grid(split)).toEqual(['a|b 1x2|<|c', 'd 2x1|e|.|f 2x1', '^|.|.|^', 'g|h 1x2|<|i']);
		expect(widths(split)).toEqual([333, 167, 167, 333]);
		expect(split.tableData?.rows.map(({ height }) => Math.round(height ?? 0))).toEqual([
			40, 20, 20, 40,
		]);
	});

	it('gives a merged cell the cells it covers back', () => {
		const uneven = table([['a', 'b', 'c']], [0.2, 0.5, 0.3]);
		const merged = changed(mergeTableCells(uneven, 0, 0, 1, 2));
		const split = splitTableCell(merged, 0, 0, 1, 2);
		expect(grid(split)).toEqual(['a/b|.|c']);
		expect(widths(split)).toEqual([200, 500, 300]);
	});

	it('uses the grid lines that are there when they are where a part ends', () => {
		const merged = changed(mergeTableCells(letters(), 0, 0, 2, 2));
		const split = splitTableCell(merged, 0, 0, 1, 4);
		expect(grid(split)).toEqual([
			'a/b/d/e 2x1|. 2x1|. 2x1|. 2x1|c',
			'^|^|^|^|f',
			'g 1x2|<|h 1x2|<|i',
		]);
		expect(widths(split)).toEqual([167, 167, 167, 167, 333]);
	});

	it('gives the new cells the look of the one they come from', () => {
		const styled = letters();
		styled.tableData!.rows[1]!.cells[1]!.style = { backgroundColor: '#FF0000' };
		const [, row, below] = changed(splitTableCell(styled, 1, 1, 2, 2)).tableData!.rows;
		for (const cells of [row?.cells, below?.cells])
			expect(cells?.slice(1, 3).map(({ style }) => style?.backgroundColor)).toEqual([
				'#FF0000',
				'#FF0000',
			]);
	});

	it('bounds the parts and the table', () => {
		expect(splitTableCell(letters(), 0, 0, 101, 1)).toMatch('at most');
		const large = table(Array.from({ length: 100 }, () => Array<string>(100).fill('')));
		expect(splitTableCell(large, 0, 0, 2, 1)).toMatch('more than 10000 cells');
	});
});
