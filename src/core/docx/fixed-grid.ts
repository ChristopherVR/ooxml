import {
	NOMINAL_TEXT_COLUMN_TWIPS,
	OUTER_STROKES_TWIPS,
	spacedFixedGrid,
	type FixedGridTable,
} from './fixed-grid-spacing';
import { gridPrefixSums, spanWidth } from './layout/grid-sums';
import { distributeColumns, type AutofitColumn } from './layout/table-autofit-distribute';
import { applyPreferredSpans, type PreferredSpan } from './layout/table-autofit-spans';
import { widthFraction } from './table-width';
import { twips, type Twips } from './units';

const DEFAULT_SIDE_MARGIN_TWIPS = 108;
/** Word's own rounding of a saved grid: one this close to the computed one is left as it is. */
const SAVED_ROUNDING_TWIPS = 2;
const PX = 1 / 15;
/** Wider than any column in twips. */
const MAX_PX = 1e6;

/** What a column asks for, a percentage before a width. */
const asked = (column: AutofitColumn) =>
	(column.preferredFraction ?? 0) * MAX_PX + (column.preferredPx ?? 0);

/**
 * What the cells of a fixed-layout table ask of its columns (`distributeColumns`): a cell without a
 * width asks for the grid columns it covers, and no cell is narrower than both its margins and
 * 20 twips (a column that only gaps or parts of merged cells cover can be).
 */
export function fixedTableColumns(table: FixedGridTable, grid: readonly number[]): AutofitColumn[] {
	const margins = table.cellMargins;
	const narrowest = Math.max(
		30,
		(margins?.left ?? DEFAULT_SIDE_MARGIN_TWIPS) +
			(margins?.right ?? DEFAULT_SIDE_MARGIN_TWIPS) +
			20,
	);
	const columns = grid.map((): AutofitColumn => ({ minPx: 0, maxPx: 0 }));
	const covered = grid.map(() => false);
	const merged = new Map<string, [start: number, end: number]>();
	const sums = gridPrefixSums(grid);
	const spans: PreferredSpan[] = [];
	const ask = (start: number, end: number, widthTwips?: number, widthPercent?: number) => {
		if (end > grid.length || end <= start) return undefined;
		covered.fill(true, start, end);
		const fraction = widthFraction(widthPercent);
		const widthPx =
			fraction === undefined
				? (widthTwips || spanWidth(grid, sums, start, end - start)) * PX
				: undefined;
		if (end - start > 1) {
			spans.push({ start, end, widthPx, fraction });
			return undefined;
		}
		const column = columns[start]!;
		if (fraction !== undefined)
			column.preferredFraction = Math.max(column.preferredFraction ?? 0, fraction);
		else column.preferredPx = Math.max(column.preferredPx ?? 0, widthPx!);
		return column;
	};
	for (const [index, row] of table.rows.entries()) {
		// The grid columns a row leaves empty before and after its cells count as cells.
		const gaps = table.rowProperties?.[index];
		let start = gaps?.gridBefore ?? 0;
		ask(0, start, gaps?.widthBeforeTwips, gaps?.widthBeforePercent);
		for (const cell of row) {
			const end = start + (cell.gridSpan ?? 1);
			if (cell.verticalMerge !== 'continue') {
				const column = ask(start, end, cell.widthTwips, cell.widthPercent);
				if (column) column.minPx = narrowest * PX;
				else if (end <= grid.length && end > start) merged.set(`${start}:${end}`, [start, end]);
			}
			start = end;
		}
		ask(start, start + (gaps?.gridAfter ?? 0), gaps?.widthAfterTwips, gaps?.widthAfterPercent);
	}
	// A column that only merged cells cover starts empty, and gets no room when they give it none;
	// one that no cell covers keeps its grid width.
	for (const [index, column] of columns.entries())
		if (column.preferredPx === undefined && column.preferredFraction === undefined)
			column.preferredPx = covered[index] ? 0 : grid[index]! * PX;
	applyPreferredSpans(columns, spans);
	for (const [start, end] of merged.values()) {
		const own = columns.slice(start, end);
		const missing = narrowest * PX - own.reduce((sum, column) => sum + column.minPx, 0);
		const widest = own.reduce((best, column) => (asked(column) >= asked(best) ? column : best));
		if (missing > 0) widest.minPx += missing;
	}
	return columns;
}

/**
 * The column widths (twips) Word lays a fixed-layout table out with (measured,
 * `__fixtures__/table-fixed` and `table-word-layout`). Word rebuilds the grid from the cells: each
 * column takes its widest cell, a cell without a width counting with its grid width, and a merged
 * cell widens its last column to reach its own width. From there the rules are those of AutoFit
 * (`distributeColumns`) with both cell margins and 20 twips as the minimum of every cell: a
 * table with a width of its own (`w:tblW`) grows or shrinks its columns to it, percentages are of
 * the table width, and a table without one is as wide as its columns. Continuation cells of a
 * vertical merge do not count. `textColumnTwips` sizes a percentage table width.
 */
export function fixedTableGrid(
	table: FixedGridTable,
	textColumnTwips = NOMINAL_TEXT_COLUMN_TWIPS,
	/** The first row's cell spacing: what the widths of the cells leave around them. */
	spacingTwips?: number,
): Twips[] | undefined {
	const grid = table.grid;
	if (!grid?.length || table.layout !== 'fixed') return grid;
	if (spacingTwips)
		return spacedFixedGrid(table, grid, spacingTwips, textColumnTwips, fixedTableGrid);
	const share = widthFraction(table.widthPercent);
	const room = textColumnTwips - OUTER_STROKES_TWIPS;
	const own = table.widthTwips || (share !== undefined ? share * room : undefined);
	const columns = fixedTableColumns(table, grid);
	const percent = columns.some((column) => column.preferredFraction !== undefined);
	const widths = distributeColumns(columns, {
		availablePx: percent ? room * PX : Number.MAX_SAFE_INTEGER,
		...(own !== undefined ? { targetPx: own * PX } : {}),
	});
	// Word keeps what it saved when that already is the grid above, also at another table width.
	const sum = (values: readonly number[]) => values.reduce((total, width) => total + width, 0);
	const scale = share !== undefined ? sum(grid) / Math.max(1, sum(widths)) : 1;
	const saved = widths.every(
		(width, index) => Math.abs(width * scale - grid[index]!) <= SAVED_ROUNDING_TWIPS,
	);
	return saved ? grid : widths.map(twips);
}
