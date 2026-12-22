/**
 * Draw Table and Eraser: what a line drawn over a table does to its cells.
 *
 * A line across cells splits them, a line along an edge gives that edge the pen's border, and a
 * line from corner to corner of one cell is its diagonal border. Erasing the edge between two
 * cells merges them when together they form a rectangle; any other erased edge loses its line.
 *
 * Positions are fractions of the table's width and height in the direction of its logical columns,
 * so the caller owns the pixels, the zoom and right-to-left mirroring.
 */
import type { PptxTableData, TablePptxElement, TextSegment } from '../../core/types';
import { updateMergeAttrsInRawXml } from '../../core/core/runtime/table-cell-rawxml-ops';
import { CELL_LINE_KEYS, type CellSide } from '../../core/utils/table-cell-lines';
import { NO_TABLE_EDGE, withTableEdge } from './table-cell-edges';
import type { TableEdgeLine } from './table-cell-edges';
import { insertTableElementColumn, insertTableElementRow } from './table-data-grid-ops';
import { tableCellSegments, withCellSegments } from './table-cell-rich-text';
import { tableCellSourceXml } from './table-cell-source';
import { mergeCells, splitCell } from './table-merge';
import type { CellRect } from './table-merge';

/** Where the grid lines are, outer edges included, and how close counts as on a line. */
export interface TableDrawGrid {
	columns: readonly number[];
	rows: readonly number[];
	snapX: number;
	snapY: number;
	/** The first column is on the right, which mirrors which diagonal a stroke is. */
	rtl?: boolean;
}

export interface TableStroke {
	x0: number;
	y0: number;
	x1: number;
	y1: number;
}

type Axis = 'column' | 'row';

/** A straight stroke: across `axis` at `at`, running over the other axis' bands `from` to `to`. */
interface Straight {
	axis: Axis;
	at: number;
	from: number;
	to: number;
}

function regionsOf(data: PptxTableData): CellRect[] {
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
const span = (region: CellRect, axis: Axis): [number, number] =>
	axis === 'column' ? [region.startCol, region.endCol] : [region.startRow, region.endRow];
const other = (axis: Axis): Axis => (axis === 'column' ? 'row' : 'column');
const edges = (grid: TableDrawGrid, axis: Axis) => (axis === 'column' ? grid.columns : grid.rows);

function part(region: CellRect, axis: Axis, from: number, to: number): CellRect {
	return axis === 'column'
		? { ...region, startCol: from, endCol: to }
		: { ...region, startRow: from, endRow: to };
}

function straighten(stroke: TableStroke, grid: TableDrawGrid): Straight {
	const across = Math.abs(stroke.x1 - stroke.x0) / grid.snapX;
	const down = Math.abs(stroke.y1 - stroke.y0) / grid.snapY;
	return down >= across
		? {
				axis: 'column',
				at: (stroke.x0 + stroke.x1) / 2,
				from: Math.min(stroke.y0, stroke.y1),
				to: Math.max(stroke.y0, stroke.y1),
			}
		: {
				axis: 'row',
				at: (stroke.y0 + stroke.y1) / 2,
				from: Math.min(stroke.x0, stroke.x1),
				to: Math.max(stroke.x0, stroke.x1),
			};
}

/** The bands a line covers: at least half of the band, or the band the line's middle is in. */
function coveredBands(line: Straight, grid: TableDrawGrid): Set<number> {
	const bands = new Set<number>();
	const bounds = edges(grid, other(line.axis));
	const middle = (line.from + line.to) / 2;
	for (let band = 0; band + 1 < bounds.length; band++) {
		const start = bounds[band]!;
		const end = bounds[band + 1]!;
		const overlap = Math.min(line.to, end) - Math.max(line.from, start);
		if (overlap >= (end - start) / 2 || (middle >= start && middle < end)) bands.add(band);
	}
	return bands;
}

function crosses(region: CellRect, axis: Axis, bands: ReadonlySet<number>): boolean {
	const [first, last] = span(region, other(axis));
	for (let band = first; band <= last; band++) if (bands.has(band)) return true;
	return false;
}

/** The grid line within snapping distance of `at`, or -1. */
function lineAt(at: number, grid: TableDrawGrid, axis: Axis): number {
	const snap = axis === 'column' ? grid.snapX : grid.snapY;
	let best = -1;
	let distance = snap;
	for (const [index, edge] of edges(grid, axis).entries()) {
		const gap = Math.abs(at - edge);
		if (gap <= distance) {
			best = index;
			distance = gap;
		}
	}
	return best;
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
function edgeRegion(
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
function merged(data: PptxTableData, region: CellRect, source?: TablePptxElement): PptxTableData {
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

function withData(
	before: TablePptxElement,
	element: TablePptxElement,
	data: PptxTableData,
): TablePptxElement {
	if (data === before.tableData) return before;
	const rawXml = updateMergeAttrsInRawXml(element, data);
	return { ...element, tableData: data, ...(rawXml && { rawXml }) };
}

const SIDES = {
	column: { before: 'right', after: 'left' },
	row: { before: 'bottom', after: 'top' },
} as const;

/** Split every region the line crosses at grid line `index`, and draw the line there. */
function splitAt(
	data: PptxTableData,
	regions: readonly CellRect[],
	axis: Axis,
	index: number,
	line: TableEdgeLine,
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
			next = edgeRegion(next, parts[0]!, SIDES[axis].before, line);
			next = edgeRegion(next, parts[1]!, SIDES[axis].after, line);
		} else {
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

/** The cell a stroke is a diagonal of: it stays inside it and spans over half of both sides. */
function diagonalCell(
	stroke: TableStroke,
	grid: TableDrawGrid,
	regions: readonly CellRect[],
): CellRect | undefined {
	const width = Math.abs(stroke.x1 - stroke.x0);
	const height = Math.abs(stroke.y1 - stroke.y0);
	if (width <= grid.snapX || height <= grid.snapY) return undefined;
	return regions.find((region) => {
		const left = grid.columns[region.startCol]!;
		const right = grid.columns[region.endCol + 1]!;
		const top = grid.rows[region.startRow]!;
		const bottom = grid.rows[region.endRow + 1]!;
		return (
			Math.min(stroke.x0, stroke.x1) >= left - grid.snapX &&
			Math.max(stroke.x0, stroke.x1) <= right + grid.snapX &&
			Math.min(stroke.y0, stroke.y1) >= top - grid.snapY &&
			Math.max(stroke.y0, stroke.y1) <= bottom + grid.snapY &&
			width >= (right - left) / 2 &&
			height >= (bottom - top) / 2
		);
	});
}

function validGrid(data: PptxTableData, grid: TableDrawGrid): boolean {
	return (
		grid.columns.length === data.columnWidths.length + 1 &&
		grid.rows.length === data.rows.length + 1 &&
		grid.snapX > 0 &&
		grid.snapY > 0
	);
}

/** Draw a line over the table. Returns `element` itself when the line changes nothing. */
export function drawTableStroke(
	element: TablePptxElement,
	stroke: TableStroke,
	grid: TableDrawGrid,
	line: TableEdgeLine,
): TablePptxElement {
	const data = element.tableData;
	if (!data || !validGrid(data, grid)) return element;
	if (
		Math.abs(stroke.x1 - stroke.x0) <= grid.snapX &&
		Math.abs(stroke.y1 - stroke.y0) <= grid.snapY
	) {
		return element;
	}
	const regions = regionsOf(data);
	const diagonal = diagonalCell(stroke, grid, regions);
	if (diagonal) {
		const down = (stroke.x1 - stroke.x0) * (stroke.y1 - stroke.y0) > 0 !== Boolean(grid.rtl);
		const keys = CELL_LINE_KEYS[down ? 'diagonalDown' : 'diagonalUp'];
		const cell = data.rows[diagonal.startRow]!.cells[diagonal.startCol]!;
		const style = { ...cell.style, [keys.width]: line.width, [keys.color]: line.color };
		return withData(element, element, {
			...data,
			rows: data.rows.map((row, r) =>
				r === diagonal.startRow
					? {
							...row,
							cells: row.cells.map((c) => (c === cell ? { ...c, style } : c)),
						}
					: row,
			),
		});
	}

	const straight = straighten(stroke, grid);
	const { axis } = straight;
	const bands = coveredBands(straight, grid);
	const crossed = (all: readonly CellRect[]) => all.filter((r) => crosses(r, axis, bands));
	const existing = lineAt(straight.at, grid, axis);
	if (existing >= 0) {
		return withData(element, element, splitAt(data, crossed(regions), axis, existing, line));
	}
	const bounds = edges(grid, axis);
	const band = bounds.findIndex(
		(edge, i) => i + 1 < bounds.length && straight.at > edge && straight.at < bounds[i + 1]!,
	);
	if (band < 0 || bands.size === 0) return element;

	// A new grid line: the band becomes two, and the cells the line does not cross span both.
	const share = (straight.at - bounds[band]!) / (bounds[band + 1]! - bounds[band]!);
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
		const height =
			data.rows[band]!.height ?? (element.height ?? 0) * (bounds[band + 1]! - bounds[band]!);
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
	for (const region of regions) {
		const [first, last] = span(region, axis);
		if (first > band || last < band) continue;
		const wide = part(region, axis, first, last + 1);
		next = splitCell(region.startRow, region.startCol, next);
		next = copyStyle(next, wide, data.rows[region.startRow]!.cells[region.startCol]!.style);
		next = merged(next, wide);
		spanning.push(wide);
	}
	return withData(element, grown, splitAt(next, crossed(spanning), axis, band + 1, line));
}

/** Erase the edges a stroke runs along; a click erases the nearest one. */
export function eraseTableStroke(
	element: TablePptxElement,
	stroke: TableStroke,
	grid: TableDrawGrid,
): TablePptxElement {
	const data = element.tableData;
	if (!data || !validGrid(data, grid)) return element;
	const click =
		Math.abs(stroke.x1 - stroke.x0) <= grid.snapX && Math.abs(stroke.y1 - stroke.y0) <= grid.snapY;
	const regions = regionsOf(data);
	const line = click ? nearestEdge(stroke, grid, regions) : straighten(stroke, grid);
	if (!line) return element;
	const { axis } = line;
	const index = lineAt(line.at, grid, axis);
	if (index < 0) return element;
	const bands = coveredBands(line, grid);
	const sides = SIDES[axis];
	let next = data;
	const beside = regions.filter((region) => {
		const [first, last] = span(region, axis);
		return (last === index - 1 || first === index) && crosses(region, axis, bands);
	});
	for (const region of beside) {
		if (span(region, axis)[1] !== index - 1) continue;
		const [from, to] = span(region, other(axis));
		const twin = beside.find((candidate) => {
			const [start, end] = span(candidate, other(axis));
			return span(candidate, axis)[0] === index && start === from && end === to;
		});
		if (!twin) continue;
		const [first] = span(region, axis);
		const [, last] = span(twin, axis);
		next = splitCell(region.startRow, region.startCol, next);
		next = splitCell(twin.startRow, twin.startCol, next);
		// The merged cell keeps the far edge of the cell it takes in.
		const far = data.rows[twin.startRow]!.cells[twin.startCol]!.style;
		next = merged(next, part(region, axis, first, last), element);
		next = carryFarEdge(next, region, sides.before, far);
		beside.splice(beside.indexOf(twin), 1);
		beside[beside.indexOf(region)] = { ...region, startRow: -1 };
	}
	for (const region of beside) {
		if (region.startRow < 0) continue;
		const side = span(region, axis)[1] === index - 1 ? sides.before : sides.after;
		next = edgeRegion(next, region, side, NO_TABLE_EDGE);
	}
	return withData(element, element, next);
}

function carryFarEdge(
	data: PptxTableData,
	anchor: CellRect,
	side: 'right' | 'bottom',
	from: PptxTableData['rows'][number]['cells'][number]['style'],
): PptxTableData {
	const [width, color, dash] =
		side === 'right'
			? [from?.borderRightWidth, from?.borderRightColor, from?.borderRightDash]
			: [from?.borderBottomWidth, from?.borderBottomColor, from?.borderBottomDash];
	if (width === undefined || color === undefined) return data;
	const cell = {
		...anchor,
		endRow: anchor.startRow,
		endCol: anchor.startCol,
	};
	return edgeRegion(data, cell, side, { width, color, dash: dash ?? 'solid' });
}

/** The cell edge nearest a click, within snapping distance, as a line over that one cell. */
function nearestEdge(
	{ x0, y0 }: TableStroke,
	grid: TableDrawGrid,
	regions: readonly CellRect[],
): Straight | undefined {
	let best: Straight | undefined;
	let nearest = 1;
	for (const region of regions) {
		const left = grid.columns[region.startCol]!;
		const right = grid.columns[region.endCol + 1]!;
		const top = grid.rows[region.startRow]!;
		const bottom = grid.rows[region.endRow + 1]!;
		const inRows = y0 >= top - grid.snapY && y0 <= bottom + grid.snapY;
		const inColumns = x0 >= left - grid.snapX && x0 <= right + grid.snapX;
		if (!inRows || !inColumns) continue;
		for (const at of [left, right]) {
			const gap = Math.abs(x0 - at) / grid.snapX;
			if (gap < nearest) {
				nearest = gap;
				best = { axis: 'column', at, from: y0, to: y0 };
			}
		}
		for (const at of [top, bottom]) {
			const gap = Math.abs(y0 - at) / grid.snapY;
			if (gap < nearest) {
				nearest = gap;
				best = { axis: 'row', at, from: x0, to: x0 };
			}
		}
	}
	return best;
}
