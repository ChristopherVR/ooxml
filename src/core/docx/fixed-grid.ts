import { percentFixedGrid } from './fixed-grid-percent';
import { spacedFixedGrid, type FixedGridTable } from './fixed-grid-spacing';
import { twips, type Twips } from './units';

/**
 * The column widths (twips) Word lays a fixed-layout table out with. Word rebuilds the grid from
 * the cells' `w:tcW` when they disagree with `w:tblGrid`: each column takes the widest single cell
 * in it, a spanning cell widens its last column to reach its own width, and a column no cell sizes
 * keeps its grid width. Continuation cells of a vertical merge do not count, and a table with its
 * own `w:tblW` keeps the grid (measured, `table-word-layout` s25 and w01-w08). Percentage cell
 * widths follow `percentFixedGrid`, and `textColumnTwips` sizes a percentage table width.
 */
export function fixedTableGrid(
	table: FixedGridTable,
	textColumnTwips?: number,
	/** The first row's cell spacing: what the widths of the cells leave around them. */
	spacingTwips?: number,
): Twips[] | undefined {
	const grid = table.grid;
	if (!grid?.length || table.layout !== 'fixed') return grid;
	if (spacingTwips)
		return spacedFixedGrid(table, grid, spacingTwips, textColumnTwips, fixedTableGrid);
	if (table.widthTwips || table.widthPercent !== undefined) {
		const percent = percentFixedGrid(table, [], textColumnTwips);
		return percent ? percent.map(twips) : grid;
	}
	const columns: (number | undefined)[] = grid.map(() => undefined);
	const spans: { start: number; span: number; width: number }[] = [];
	for (const [index, row] of table.rows.entries()) {
		// A row starts after the grid columns its `w:gridBefore` leaves empty.
		let start = table.rowProperties?.[index]?.gridBefore ?? 0;
		for (const cell of row) {
			const span = cell.gridSpan ?? 1;
			const width = cell.verticalMerge === 'continue' ? 0 : (cell.widthTwips ?? 0);
			if (width > 0 && start + span <= grid.length) {
				if (span === 1) columns[start] = Math.max(columns[start] ?? 0, width);
				else spans.push({ start, span, width });
			}
			start += span;
		}
	}
	const percent = percentFixedGrid(table, columns, textColumnTwips);
	if (percent) return percent.map(twips);
	const widthOf = (index: number) => columns[index] ?? grid[index]!;
	for (const { start, span, width } of spans) {
		const last = start + span - 1;
		let before = 0;
		for (let index = start; index < last; index++) before += widthOf(index);
		columns[last] = Math.max(columns[last] ?? 0, width - before);
	}
	if (columns.every((width, index) => width === undefined || width === grid[index])) return grid;
	return grid.map((_, index) => twips(widthOf(index)));
}
