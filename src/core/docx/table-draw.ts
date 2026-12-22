// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Word's freeform Draw Table, on the table model (table-erase.ts is its Eraser). A line drawn across
// one or several cells splits each of them: a vertical line at the drawn position, adding a grid
// column when no column boundary is near; a horizontal line by a new row the other cells of the row
// run through, or at the nearest row boundary of vertical merges. The editor measures the pointer
// against the cells it hit and passes the position as a fraction of the first one; everything here
// works on the grid (`w:tblGrid`, `gridSpan`, `vMerge`).
import type { Table } from './model';
import {
	continuationsOf,
	mergeOrigin,
	rowSpanOf,
	tableGrid,
	tooManyColumns,
	type GridCell,
	type TableGrid,
} from './table-grid';
import { copyTable, emptyCell, type IdFactory } from './table-structure-cells';
import { insertRow, normalizeMerges } from './table-structure';
import { hasRowGaps, settleRowGaps, widenRowGap } from './table-structure-gaps';
import type { Twips } from './units';

/** A cell of `Table.rows`: its row and its position in that row. */
export interface DrawCellRef {
	row: number;
	index: number;
}

/** A line drawn across a cell, at `fraction` (0 to 1) of its width or height. */
export interface DrawnLine extends DrawCellRef {
	orientation: 'vertical' | 'horizontal';
	fraction: number;
	/** The other cells the line runs through (cells it does not reach are left alone). */
	through?: readonly DrawCellRef[];
}

export interface DrawOptions {
	/** Total width the grid takes when the table has no `w:tblGrid` (columns are then even). */
	defaultWidthTwips?: number;
}

/** Closer than this to an existing column boundary, a vertical line snaps to it (0.05 inch). */
export const DRAW_SNAP_TWIPS = 72;
/** The narrowest cell a drawn line may leave on either side (0.08 inch). */
export const DRAW_MIN_CELL_TWIPS = 115;
/** The smallest table a drawn rectangle makes (0.1 inch square). */
export const DRAW_MIN_TABLE_TWIPS = 144;

const clampFraction = (value: number): number =>
	Number.isFinite(value) ? Math.min(1, Math.max(0, value)) : 0.5;

function widthsOf(table: Table, columns: number, options: DrawOptions): number[] | undefined {
	if (table.grid?.length === columns) return table.grid.map(Number);
	const total = options.defaultWidthTwips;
	if (!total || !Number.isFinite(total) || total <= 0) return undefined;
	const each = Math.floor(total / columns);
	return Array.from({ length: columns }, (_, i) =>
		i === columns - 1 ? total - each * (columns - 1) : each,
	);
}

const sum = (values: number[], from: number, to: number): number =>
	values.slice(from, to).reduce((total, value) => total + value, 0);

/** The size, in twips, of the one-cell table a rectangle drawn in the body makes. */
export function drawnTableBox(
	widthTwips: number,
	heightTwips: number,
	maxWidthTwips?: number,
): { widthTwips: Twips; heightTwips: Twips } | undefined {
	if (!Number.isFinite(widthTwips) || !Number.isFinite(heightTwips)) return undefined;
	if (widthTwips < DRAW_MIN_TABLE_TWIPS || heightTwips < DRAW_MIN_TABLE_TWIPS) return undefined;
	const width =
		maxWidthTwips && maxWidthTwips > 0 ? Math.min(widthTwips, maxWidthTwips) : widthTwips;
	return { widthTwips: Math.round(width) as Twips, heightTwips: Math.round(heightTwips) as Twips };
}

/**
 * Splits the cells a line was drawn across. Returns the edited table, or undefined when the line
 * lands too near the edges of every cell or the table is not a consistent grid.
 */
export function drawTableLine(
	table: Table,
	line: DrawnLine,
	newId: IdFactory,
	options: DrawOptions = {},
): Table | undefined {
	const grid = tableGrid(table);
	const entry = grid?.rows[line.row]?.[line.index];
	if (!grid || !entry) return undefined;
	const first = mergeOrigin(grid, entry);
	const crossed = new Set([first]);
	for (const { row, index } of line.through ?? []) {
		const other = grid.rows[row]?.[index];
		if (other) crossed.add(mergeOrigin(grid, other));
	}
	const fraction = clampFraction(line.fraction);
	return line.orientation === 'horizontal'
		? splitAcross(table, grid, first, crossed, fraction, newId)
		: splitDown(table, grid, first, crossed, fraction, newId, options);
}

/** Splits the crossed cells with a horizontal line. */
function splitAcross(
	table: Table,
	grid: TableGrid,
	first: GridCell,
	crossed: ReadonlySet<GridCell>,
	fraction: number,
	newId: IdFactory,
): Table | undefined {
	const single = [...crossed].find((cell) => rowSpanOf(grid, cell) === 1);
	if (single) return splitRow(table, grid, single.row, crossed, newId);
	// Vertical merges alone come apart at the row boundary nearest the line.
	const height = rowSpanOf(grid, first);
	const at = first.row + Math.min(height - 1, Math.max(1, Math.round(fraction * height)));
	const next = copyTable(table);
	for (const origin of crossed) {
		if (at <= origin.row) continue;
		const below = continuationsOf(grid, origin)[at - origin.row - 1];
		const cell = below && next.rows[below.row]?.[below.index];
		if (cell) cell.verticalMerge = 'restart';
	}
	normalizeMerges(next);
	return next;
}

/** Puts a row below `row`: the crossed cells get a cell of their own in it, the others run through. */
function splitRow(
	table: Table,
	grid: TableGrid,
	row: number,
	crossed: ReadonlySet<GridCell>,
	newId: IdFactory,
): Table | undefined {
	const next = insertRow(table, row, 'below', newId);
	if (!next) return undefined;
	for (const entry of grid.rows[row] ?? []) {
		const above = next.rows[row]?.[entry.index];
		const below = next.rows[row + 1]?.[entry.index];
		if (!above || !below) return undefined;
		if (!crossed.has(mergeOrigin(grid, entry))) {
			below.verticalMerge = 'continue';
			above.verticalMerge ??= 'restart';
		} else if (grid.cellAt(row + 1, entry.col)?.cell.verticalMerge === 'continue')
			below.verticalMerge = 'restart';
		else delete below.verticalMerge;
	}
	normalizeMerges(next);
	return tableGrid(next) ? next : undefined;
}

/** Splits the crossed cells with a vertical line. */
function splitDown(
	table: Table,
	grid: TableGrid,
	first: GridCell,
	crossed: ReadonlySet<GridCell>,
	fraction: number,
	newId: IdFactory,
	options: DrawOptions,
): Table | undefined {
	const widths = widthsOf(table, grid.columns, options);
	if (!widths) return undefined;
	const left = sum(widths, 0, first.col);
	const x = left + fraction * sum(widths, first.col, first.col + first.span);
	// The cells the line leaves room in on both sides; it runs along the edge of the others.
	const cells = [...crossed].filter((cell) => {
		const start = sum(widths, 0, cell.col);
		const end = sum(widths, 0, cell.col + cell.span);
		return x - start >= DRAW_MIN_CELL_TWIPS && end - x >= DRAW_MIN_CELL_TWIPS;
	});
	if (!cells.length) return undefined;
	// A column boundary inside a cell near the line is used as it is.
	let boundary: number | undefined;
	let best = DRAW_SNAP_TWIPS + 1;
	for (let k = 1; k < grid.columns; k++) {
		if (!cells.some((cell) => cell.col < k && k < cell.col + cell.span)) continue;
		const distance = Math.abs(sum(widths, 0, k) - x);
		if (distance < best) [boundary, best] = [k, distance];
	}
	const next = copyTable(table);
	next.grid = widths.map((w) => w as Twips);
	const cut = boundary === undefined ? cutColumn(next, grid, widths, x) : undefined;
	if (boundary === undefined && cut === undefined) return undefined;
	const at = boundary ?? (cut as number) + 1;
	const gridWidths = next.grid.map(Number);
	for (const origin of cells) {
		// The line lies inside every one of these cells, so a cut widens each by one column.
		const start = origin.col;
		const end = start + origin.span + (cut === undefined ? 0 : 1);
		for (const member of [origin, ...continuationsOf(grid, origin)]) {
			const row = next.rows[member.row];
			const cell = row?.[member.index];
			if (!row || !cell) return undefined;
			const sized = cell.widthTwips !== undefined;
			const width = sized ? (sum(gridWidths, at, end) as Twips) : undefined;
			const right = emptyCell(newId, cell, end - at, width);
			if (cell.verticalMerge) right.verticalMerge = cell.verticalMerge;
			if (at - start > 1) cell.gridSpan = at - start;
			else delete cell.gridSpan;
			if (sized) cell.widthTwips = sum(gridWidths, start, at) as Twips;
			row.splice(member.index + 1, 0, right);
		}
	}
	if (tooManyColumns(gridWidths.length, grid.columns)) return undefined;
	if (hasRowGaps(next) && !settleRowGaps(next)) return undefined;
	return tableGrid(next) ? next : undefined;
}

/**
 * Cuts the grid column under `x` in two, and widens every cell over it to keep covering it.
 * Returns the column, or undefined when the line lies on its edge.
 */
function cutColumn(
	next: Table,
	grid: TableGrid,
	widths: readonly number[],
	x: number,
): number | undefined {
	let column = 0;
	let start = 0;
	while (column < widths.length - 1 && start + (widths[column] ?? 0) <= x)
		start += widths[column++] ?? 0;
	const cut = Math.round(x - start);
	const rest = (widths[column] ?? 0) - cut;
	if (cut <= 0 || rest <= 0) return undefined;
	next.grid?.splice(column, 1, cut as Twips, rest as Twips);
	grid.rows.forEach((cells, r) => {
		const over = cells.find((e) => e.col <= column && column < e.col + e.span);
		const cell = over && next.rows[r]?.[over.index];
		if (cell) cell.gridSpan = (cell.gridSpan ?? 1) + 1;
		else widenRowGap(next, r, column);
	});
	return column;
}
