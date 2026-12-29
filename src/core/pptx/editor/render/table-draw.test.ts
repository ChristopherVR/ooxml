import type { PptxTableData, TablePptxElement } from '../../index';
import { describe, expect, it } from 'vitest';

import { drawTableStroke, eraseTableStroke } from './table-draw';
import type { TableDrawGrid } from './table-draw';
import { mergeCells } from './table-merge';

const PEN = { width: 2, color: '#ff0000', dash: 'dash' };

function table(rows = 2, columns = 2): TablePptxElement {
	return {
		id: 't',
		type: 'table',
		x: 0,
		y: 0,
		width: 200,
		height: rows * 40,
		tableData: {
			columnWidths: Array.from({ length: columns }, () => 1 / columns),
			rows: Array.from({ length: rows }, (_, r) => ({
				height: 40,
				cells: Array.from({ length: columns }, (_c, c) => ({ text: `${r}${c}`, style: {} })),
			})),
		} as PptxTableData,
	} as TablePptxElement;
}

function grid(element: TablePptxElement, rtl = false): TableDrawGrid {
	const { columnWidths, rows } = element.tableData!;
	const lines = (shares: readonly number[]) =>
		shares.reduce<number[]>((all, share) => [...all, all.at(-1)! + share], [0]);
	return {
		columns: lines(columnWidths),
		rows: lines(rows.map((row) => (row.height ?? 0) / element.height)),
		snapX: 0.02,
		snapY: 0.02,
		rtl,
	};
}

const vertical = (x: number, y0 = 0, y1 = 1) => ({ x0: x, y0, x1: x, y1 });
const horizontal = (y: number, x0 = 0, x1 = 1) => ({ x0, y0: y, x1, y1: y });
const draw = (element: TablePptxElement, stroke: Parameters<typeof drawTableStroke>[1]) =>
	drawTableStroke(element, stroke, grid(element), PEN);
const cellOf = (element: TablePptxElement, row: number, column: number) =>
	element.tableData!.rows[row]!.cells[column]!;

describe('drawTableStroke', () => {
	it('splits a column where the line crosses it, and draws the line', () => {
		const next = draw(table(), vertical(0.25));
		expect(next.tableData!.columnWidths).toEqual([0.25, 0.25, 0.5]);
		expect(cellOf(next, 0, 0)).toMatchObject({
			text: '00',
			style: { borderRightWidth: 2, borderRightColor: '#ff0000', borderRightDash: 'dash' },
		});
		expect(cellOf(next, 1, 1)).toMatchObject({ text: '', style: { borderLeftWidth: 2 } });
		expect(cellOf(next, 0, 2).text).toBe('01');
	});

	it('lets the cells a short line does not cross span the new column', () => {
		const next = draw(table(), vertical(0.25, 0, 0.5));
		expect(cellOf(next, 0, 0).gridSpan ?? 1).toBe(1);
		expect(cellOf(next, 1, 0)).toMatchObject({ text: '10', gridSpan: 2 });
		expect(cellOf(next, 1, 1).hMerge).toBe(true);
	});

	it('keeps the formatted text of the cells it passes, spaces at the end included', () => {
		const element = table();
		const textRuns = [{ text: 'Rich ', bold: true }];
		Object.assign(cellOf(element, 1, 0), { text: 'Rich ', textRuns });
		const next = draw(element, vertical(0.25, 0, 0.5));
		expect(cellOf(next, 1, 0)).toMatchObject({ text: 'Rich ', textRuns, gridSpan: 2 });
	});

	it('splits a row and keeps the table height', () => {
		const next = draw(table(), horizontal(0.125));
		expect(next.tableData!.rows.map((row) => row.height)).toEqual([10, 30, 40]);
		expect(cellOf(next, 0, 0).style).toMatchObject({ borderBottomWidth: 2 });
	});

	it('gives an existing edge the pen on both sides', () => {
		const next = draw(table(), vertical(0.505));
		expect(next.tableData!.columnWidths).toHaveLength(2);
		expect(cellOf(next, 0, 0).style).toMatchObject({ borderRightWidth: 2 });
		expect(cellOf(next, 0, 1).style).toMatchObject({ borderLeftWidth: 2 });
	});

	it('splits a merged cell on the grid line inside it', () => {
		const element = table();
		const merged = {
			...element,
			tableData: mergeCells(
				[
					{ row: 0, col: 0 },
					{ row: 0, col: 1 },
				],
				element.tableData!,
			),
		};
		const next = draw(merged, vertical(0.5, 0, 0.45));
		expect(cellOf(next, 0, 0).gridSpan ?? 1).toBe(1);
		expect(cellOf(next, 0, 1).hMerge).toBeFalsy();
		expect(next.tableData!.columnWidths).toHaveLength(2);
	});

	it('draws a diagonal inside one cell, mirrored right to left', () => {
		const element = table();
		const stroke = { x0: 0.02, y0: 0.03, x1: 0.48, y1: 0.47 };
		expect(cellOf(draw(element, stroke), 0, 0).style).toMatchObject({ borderDiagDownWidth: 2 });
		const mirrored = drawTableStroke(element, stroke, grid(element, true), PEN);
		expect(cellOf(mirrored, 0, 0).style).toMatchObject({ borderDiagUpWidth: 2 });
	});

	it('changes nothing for a dot, a line outside, or a grid that does not fit', () => {
		const element = table();
		expect(draw(element, { x0: 0.2, y0: 0.2, x1: 0.2, y1: 0.2 })).toBe(element);
		expect(draw(element, vertical(1.4))).toBe(element);
		expect(
			drawTableStroke(element, vertical(0.2), { ...grid(element), columns: [0, 1] }, PEN),
		).toBe(element);
	});
});

describe('eraseTableStroke', () => {
	it('merges the two cells beside an erased edge', () => {
		const element = table();
		const next = eraseTableStroke(element, vertical(0.5, 0, 0.45), grid(element));
		expect(cellOf(next, 0, 0)).toMatchObject({ gridSpan: 2 });
		expect(cellOf(next, 0, 1).hMerge).toBe(true);
		expect(cellOf(next, 1, 0).gridSpan ?? 1).toBe(1);
	});

	it('merges on a click on the edge', () => {
		const element = table();
		const click = { x0: 0.25, y0: 0.5, x1: 0.25, y1: 0.5 };
		const next = eraseTableStroke(element, click, grid(element));
		expect(cellOf(next, 0, 0)).toMatchObject({ rowSpan: 2 });
		expect(cellOf(next, 1, 0).vMerge).toBe(true);
	});

	it('leaves the outer edges, by a stroke or a click', () => {
		const element = table();
		for (const stroke of [
			vertical(0, 0, 1),
			vertical(1, 0, 1),
			horizontal(0, 0, 1),
			{ x0: 0.25, y0: 0.995, x1: 0.25, y1: 0.995 },
		]) {
			expect(eraseTableStroke(element, stroke, grid(element))).toBe(element);
		}
	});

	it('removes only the line where the two cells do not form a rectangle', () => {
		const element = table();
		element.tableData = mergeCells(
			[
				{ row: 0, col: 0 },
				{ row: 1, col: 0 },
			],
			element.tableData!,
		);
		const next = eraseTableStroke(element, vertical(0.5, 0, 0.45), grid(element));
		expect(cellOf(next, 0, 0).style).toMatchObject({ borderRightWidth: 0 });
		expect(cellOf(next, 0, 1).style).toMatchObject({ borderLeftWidth: 0 });
		expect(cellOf(next, 0, 0).gridSpan ?? 1).toBe(1);
		expect(cellOf(next, 1, 1).style).not.toHaveProperty('borderLeftWidth');
	});

	it('undoes a drawn line', () => {
		const drawn = draw(table(), vertical(0.25));
		const erased = eraseTableStroke(drawn, vertical(0.25), grid(drawn));
		expect(cellOf(erased, 0, 0)).toMatchObject({ text: '00', gridSpan: 2 });
	});

	it('changes nothing away from an edge', () => {
		const element = table();
		expect(eraseTableStroke(element, vertical(0.2), grid(element))).toBe(element);
	});
});
