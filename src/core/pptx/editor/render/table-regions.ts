/**
 * The cells of a table as the rectangles they cover, and what cuts and joins them: merging a
 * rectangle with the text of all its cells, splitting at a grid line, and adding a grid line.
 */
import type { PptxTableData, TablePptxElement, TextSegment } from '../../core/types';
import { updateMergeAttrsInRawXml } from '../../core/core/runtime/table-cell-rawxml-ops';
import type { CellSide } from '../../core/utils/table-cell-lines';
import { withTableEdge } from './table-cell-edges';
import type { TableEdgeLine } from './table-cell-edges';
import { tableCellSegments, withCellSegments } from './table-cell-rich-text';
import { tableCellSourceXml } from './table-cell-source';
import { insertTableElementColumn, insertTableElementRow } from './table-data-grid-ops';
import { mergeCells, splitCell } from './table-merge';
import type { CellRect } from './table-merge';

export type Axis = 'column' | 'row';

export function regionsOf(data: PptxTableData): CellRect[] {
	const regions: CellRect[] = [];
	for (const [row, { cells }] of data.rows.entries()) {
		for (const [column, cell] of cells.entries()) {
			if (cell.hMerge || cell.vMerge) continue;
			regions.push({
				startRow: row,
				startCol: column,
				endRow: Math.min(data.rows.length, row + Math.max(1, cell.rowSpan ?? 1)) - 1,
				endCol: Math.min(cells.length, column + Math.max(1, cell.gridSpan ?? 1)) - 1,
			});
		}
	}
	return regions;
}

/** A region's extent along the axis a line crosses, and along the axis the line runs. */
export const span = (region: CellRect, axis: Axis): [number, number] =>
	axis === 'column' ? [region.startCol, region.endCol] : [region.startRow, region.endRow];
export const other = (axis: Axis): Axis => (axis === 'column' ? 'row' : 'column');
export function part(region: CellRect, axis: Axis, from: number, to: number): CellRect {
	return axis === 'column'
		? { ...region, startCol: from, endCol: to }
		: { ...region, startRow: from, endRow: to };
}

function mapStyles(
	data: PptxTableData,
	region: CellRect,
	restyle: (row: number, column: number) => Array<[CellSide, TableEdgeLine]>,
): PptxTableData {
	return {
		...data,
		rows: data.rows.map((row, r) =>
			r < region.startRow || r > region.endRow
				? row
				: {
						...row,
						cells: row.cells.map((cell, c) => {
							if (c < region.startCol || c > region.endCol) return cell;
							const sides = restyle(r, c);
							return sides.length === 0
								? cell
								: {
										...cell,
										style: sides.reduce(
											(style, [side, line]) => withTableEdge(style, side, line),
											cell.style ?? {},
										),
									};
						}),
					},
		),
	};
}

/** Give a region's edge on `side` one line. The anchor carries it too: it is what is drawn. */
export function edgeRegion(
	data: PptxTableData,
	region: CellRect,
	side: CellSide,
	line: TableEdgeLine,
): PptxTableData {
	const onEdge = (row: number, column: number) =>
		side === 'top'
			? row === region.startRow
			: side === 'bottom'
				? row === region.endRow
				: side === 'left'
					? column === region.startCol
					: column === region.endCol;
	return mapStyles(data, region, (row, column) =>
		onEdge(row, column) || (row === region.startRow && column === region.startCol)
			? [[side, line]]
			: [],
	);
}

/**
 * Merge a region into its first cell, which keeps the paragraphs and runs of every cell with text,
 * one after another. `source` is the element `data` came from, for the markup of those runs.
 */
export function merged(
	data: PptxTableData,
	region: CellRect,
	source?: TablePptxElement,
): PptxTableData {
	const { startRow, startCol, endRow, endCol } = region;
	if (startRow === endRow && startCol === endCol) return data;
	const next = mergeCells(
		[
			{ row: startRow, col: startCol },
			{ row: endRow, col: endCol },
		],
		data,
	);
	const own = data.rows[startRow]!.cells[startCol]!;
	const segments: TextSegment[] = [];
	let others = false;
	for (let row = startRow; row <= endRow; row++) {
		for (let column = startCol; column <= endCol; column++) {
			const cell = data.rows[row]!.cells[column]!;
			if (cell.hMerge || cell.vMerge || !cell.text?.trim()) continue;
			others ||= cell !== own;
			if (segments.length > 0) segments.push({ text: '\n', isParagraphBreak: true, style: {} });
			segments.push(...tableCellSegments(cell, source && tableCellSourceXml(source, row, column)));
		}
	}
	// With text in the first cell only, that cell stays exactly as it is.
	const content = others
		? withCellSegments({ ...own, paragraphs: own.paragraphs ?? [] }, segments)
		: own;
	return {
		...next,
		rows: next.rows.map((row, r) =>
			r === startRow
				? {
						...row,
						cells: row.cells.map((cell, c) => {
							if (c !== startCol) return cell;
							const { gridSpan, rowSpan, hMerge, vMerge } = cell;
							return { ...content, gridSpan, rowSpan, hMerge, vMerge };
						}),
					}
				: row,
		),
	};
}

export function withData(
	before: TablePptxElement,
	element: TablePptxElement,
	data: PptxTableData,
): TablePptxElement {
	if (data === before.tableData) return before;
	const rawXml = updateMergeAttrsInRawXml(element, data);
	return { ...element, tableData: data, ...(rawXml && { rawXml }) };
}

export const SIDES = {
	column: { before: 'right', after: 'left' },
	row: { before: 'bottom', after: 'top' },
} as const;

/** Split every region the line crosses at grid line `index`, and draw `line` there when given. */
export function splitAt(
	data: PptxTableData,
	regions: readonly CellRect[],
	axis: Axis,
	index: number,
	line?: TableEdgeLine,
): PptxTableData {
	let next = data;
	for (const region of regions) {
		const [first, last] = span(region, axis);
		if (last < index - 1 || first > index) continue;
		if (first < index && last >= index) {
			const anchorStyle = next.rows[region.startRow]?.cells[region.startCol]?.style;
			next = splitCell(region.startRow, region.startCol, next);
			const parts = [part(region, axis, first, index - 1), part(region, axis, index, last)];
			// The new cell looks like the one it was cut from.
			next = copyStyle(next, parts[1]!, anchorStyle);
			for (const piece of parts) next = merged(next, piece);
			if (!line) continue;
			next = edgeRegion(next, parts[0]!, SIDES[axis].before, line);
			next = edgeRegion(next, parts[1]!, SIDES[axis].after, line);
		} else if (line) {
			next = edgeRegion(next, region, last < index ? SIDES[axis].before : SIDES[axis].after, line);
		}
	}
	return next;
}

function copyStyle(
	data: PptxTableData,
	region: CellRect,
	style: PptxTableData['rows'][number]['cells'][number]['style'],
): PptxTableData {
	if (!style) return data;
	return {
		...data,
		rows: data.rows.map((row, r) =>
			r < region.startRow || r > region.endRow
				? row
				: {
						...row,
						cells: row.cells.map((cell, c) =>
							c < region.startCol || c > region.endCol ? cell : { ...cell, style: { ...style } },
						),
					},
		),
	};
}

/** Where a new grid line goes: `share` of the way through `band`, which is `height` pixels as a row. */
export interface NewGridLine {
	axis: Axis;
	band: number;
	share: number;
	height: number;
}

/**
 * Turn a band into two. Every cell of the band spans both, so the table looks as before; `spanning`
 * are those cells.
 */
export function addGridLine(
	element: TablePptxElement,
	data: PptxTableData,
	{ axis, band, share, height: bandHeight }: NewGridLine,
): { grown: TablePptxElement; next: PptxTableData; spanning: CellRect[] } {
	const grown =
		axis === 'column'
			? insertTableElementColumn(element, band, 'right')
			: insertTableElementRow(element, band, 'below');
	let next = grown.tableData!;
	if (axis === 'column') {
		const widths = [...data.columnWidths];
		const width = widths[band]!;
		widths.splice(band, 1, width * share, width * (1 - share));
		next = { ...next, columnWidths: widths };
	} else {
		const height = data.rows[band]!.height ?? bandHeight;
		next = {
			...next,
			rows: next.rows.map((row, r) =>
				r === band
					? { ...row, height: height * share }
					: r === band + 1
						? { ...row, height: height * (1 - share) }
						: row,
			),
		};
	}
	const spanning: CellRect[] = [];
	for (const region of regionsOf(data)) {
		const [first, last] = span(region, axis);
		if (first > band || last < band) continue;
		const wide = part(region, axis, first, last + 1);
		next = splitCell(region.startRow, region.startCol, next);
		next = copyStyle(next, wide, data.rows[region.startRow]!.cells[region.startCol]!.style);
		next = merged(next, wide);
		spanning.push(wide);
	}
	return { grown, next, spanning };
}
