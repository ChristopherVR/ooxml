/**
 * Merging a rectangle of table cells, spanning a cell over more or fewer of them, and splitting one
 * cell into rows and columns, with the text and the look of the cells kept.
 */
import type { PptxTableData, TablePptxElement } from '../../core/types';
import { splitCell, type CellRect } from './table-merge';
import {
	addGridLine,
	merged,
	part,
	regionsOf,
	span,
	splitAt,
	withData,
	type Axis,
} from './table-regions';

/** How close, as a part of the table, a wanted grid line counts as one that is there. */
const SAME_LINE = 1e-6;

/** The cell at a position, as the rectangle it covers; undefined where a merged cell covers it. */
export function cellRegion(data: PptxTableData, row: number, column: number): CellRect | undefined {
	return regionsOf(data).find(({ startRow, startCol }) => startRow === row && startCol === column);
}

const overlaps = (a: CellRect, b: CellRect) =>
	a.startRow <= b.endRow &&
	b.startRow <= a.endRow &&
	a.startCol <= b.endCol &&
	b.startCol <= a.endCol;
const contains = (outer: CellRect, inner: CellRect) =>
	outer.startRow <= inner.startRow &&
	outer.startCol <= inner.startCol &&
	outer.endRow >= inner.endRow &&
	outer.endCol >= inner.endCol;

/** The changed table, or the reason it cannot be changed. */
export type TableEdit = TablePptxElement | string;

/** The most rows, or columns, one cell is split into. */
export const MAX_SPLIT_PARTS = 100;
/** The most rows or columns, and the most cells, a table grows to. */
export const MAX_TABLE_SIDE = 1_000;
export const MAX_TABLE_CELLS = 10_000;

/** Why the cells of an area cannot become one, if so. */
function refusal(data: PptxTableData, area: CellRect): string | undefined {
	const [rows, columns] = [data.rows.length, data.columnWidths.length];
	if (area.endRow >= rows || area.endCol >= columns)
		return `The area is outside the table, which has ${rows} rows and ${columns} columns`;
	if (regionsOf(data).some((region) => overlaps(area, region) && !contains(area, region)))
		return 'The area cuts through a merged cell';
	return undefined;
}

const areaAt = (row: number, column: number, rows: number, columns: number): CellRect => ({
	startRow: row,
	startCol: column,
	endRow: row + rows - 1,
	endCol: column + columns - 1,
});

/**
 * Makes one cell of `rows` by `columns` cells, which keeps the paragraphs of every one with text.
 * The numbers are whole and in range: positions from 0, counts from 1.
 */
export function mergeTableCells(
	element: TablePptxElement,
	row: number,
	column: number,
	rows: number,
	columns: number,
): TableEdit {
	const data = element.tableData;
	if (!data) return 'The table has no cells';
	const area = areaAt(row, column, rows, columns);
	const refused = refusal(data, area);
	if (refused) return refused;
	const own = cellRegion(data, row, column);
	// The area is that cell already.
	if (own && contains(own, area)) return element;
	return withData(element, element, merged(data, area, element));
}

/**
 * Makes a cell span `rows` by `columns`. What it no longer spans becomes empty cells of their own;
 * the text of cells it takes in is added to its own.
 */
export function resizeTableCell(
	element: TablePptxElement,
	row: number,
	column: number,
	rows: number,
	columns: number,
): TableEdit {
	const { tableData } = element;
	if (!tableData || !cellRegion(tableData, row, column)) return 'There is no cell at this position';
	const apart = withData(element, element, splitCell(row, column, tableData));
	return mergeTableCells(apart, row, column, rows, columns);
}

/** The grid lines along an axis as parts of the table's width or height, outer edges included. */
function gridLines(element: TablePptxElement, data: PptxTableData, axis: Axis): number[] {
	const share = (element.height ?? 0) / Math.max(1, data.rows.length);
	const sizes = axis === 'column' ? data.columnWidths : data.rows.map((row) => row.height ?? share);
	const total = sizes.reduce((sum, size) => sum + size, 0);
	const lines = [0];
	for (const [index, size] of sizes.entries())
		lines.push(total > 0 ? lines[index]! + size / total : (index + 1) / sizes.length);
	return lines;
}

/** Cuts cells that lie side by side across `axis` into `count` parts each. */
function cutCells(
	element: TablePptxElement,
	cells: readonly CellRect[],
	axis: Axis,
	count: number,
): { element: TablePptxElement; cells: CellRect[] } {
	const [start, end] = span(cells[0]!, axis);
	// As many parts as grid columns or rows: the lines are there already.
	const along = end - start + 1 === count;
	let current = element;
	let rest = [...cells];
	const done: CellRect[] = [];
	const lines = gridLines(element, element.tableData!, axis);
	const [from, to] = [lines[start]!, lines[end + 1]!];
	for (let index = 1; index < count; index++) {
		const [first, last] = span(rest[0]!, axis);
		const at = along ? lines[first + 1]! : from + ((to - from) * index) / count;
		let line = lines.findIndex((position) => Math.abs(position - at) < SAME_LINE);
		let grown = current;
		let data = current.tableData!;
		let far = last;
		if (line <= first) {
			const band = lines.findIndex(
				(position, i) => i >= first && i <= last && at > position && at < lines[i + 1]!,
			);
			if (band < 0) continue;
			const share = (at - lines[band]!) / (lines[band + 1]! - lines[band]!);
			const height = (current.height ?? 0) * (lines[band + 1]! - lines[band]!);
			({ grown, next: data } = addGridLine(current, data, { axis, band, share, height }));
			line = band + 1;
			lines.splice(line, 0, at);
			far++;
		}
		const wide = rest.map((cell) => part(cell, axis, first, far));
		data = splitAt(data, wide, axis, line);
		current = withData(current, grown, data);
		done.push(...wide.map((cell) => part(cell, axis, first, line - 1)));
		rest = wide.map((cell) => part(cell, axis, line, far));
	}
	return { element: current, cells: [...done, ...rest] };
}

/**
 * Splits a cell into `rows` by `columns` cells of the same size. A merged cell split into as many
 * as it covers gets those cells back. The first new cell keeps the text, all keep the look, and the
 * other cells of the table span the new grid lines.
 */
export function splitTableCell(
	element: TablePptxElement,
	row: number,
	column: number,
	rows: number,
	columns: number,
): TableEdit {
	const data = element.tableData;
	const region = data && cellRegion(data, row, column);
	if (!region) return 'There is no cell at this position';
	if (Math.max(rows, columns) > MAX_SPLIT_PARTS)
		return `A cell is split into ${MAX_SPLIT_PARTS} rows and ${MAX_SPLIT_PARTS} columns at most`;
	const across = cutCells(element, [region], 'column', columns);
	const { element: split } = cutCells(across.element, across.cells, 'row', rows);
	const { rows: grown = [], columnWidths = [] } = split.tableData ?? {};
	if (
		Math.max(grown.length, columnWidths.length) > MAX_TABLE_SIDE ||
		grown.length * columnWidths.length > MAX_TABLE_CELLS
	)
		return `The table would have more than ${MAX_TABLE_CELLS} cells`;
	return split;
}
