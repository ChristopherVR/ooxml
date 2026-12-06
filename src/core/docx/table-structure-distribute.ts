// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Distribute Columns on a table whose cells span grid columns. Word 16 evens the cells of each
// selected row rather than the grid columns: a row of two cells over three columns gets two equal
// cells, and the grid is rebuilt from every row's cell edges (each cell's `w:gridSpan`, and each
// row's `w:gridBefore` and `w:gridAfter`, counted again on the new grid). Checked through COM:
// rows [4000 span 2][2000] and [2000][2000][2000] become [3000][3000] and [2000][2000][2000] on
// the grid 2000, 1000, 1000, 2000.
import type { Table } from './model';
import { tableGrid, type GridCell } from './table-grid';
import { copyTable, paddedRowProperties, storeRowProperties } from './table-structure-cells';
import { settleRowGaps } from './table-structure-gaps';
import { twips } from './units';

export interface DistributeRange {
	firstRow: number;
	lastRow: number;
	firstCol: number;
	lastCol: number;
}

/** The edges of grid columns, from 0 to the table width. */
function edgesOf(grid: readonly number[]): number[] {
	const edges = [0];
	for (const width of grid) edges.push((edges.at(-1) ?? 0) + width);
	return edges;
}

/**
 * Evens the widths of the cells in `range` row by row (the cells of a row that overlap the range
 * columns share their total width), and rebuilds the grid. Undefined when the table does not tile
 * its grid or a vertical merge would no longer line up with the cell it continues.
 */
export function distributeRowCells(table: Table, range: DistributeRange): Table | undefined {
	const layout = tableGrid(table, { allowTrailingGaps: true });
	const grid = table.grid?.map(Number);
	if (!layout || !grid?.length) return undefined;
	const edges = edgesOf(grid);
	// Each cell's new left and right edge, in twips from the table's left edge.
	const placed = layout.rows.map((cells, row) => {
		const spans = cells.map((entry) => ({
			entry,
			left: edges[entry.col] ?? 0,
			right: edges[entry.col + entry.span] ?? 0,
		}));
		if (row < range.firstRow || row > range.lastRow) return spans;
		const chosen = spans.filter(
			({ entry }) => entry.col <= range.lastCol && entry.col + entry.span - 1 >= range.firstCol,
		);
		const [head] = chosen;
		if (!head || chosen.length < 2) return spans;
		const start = head.left;
		const total = (chosen.at(-1)?.right ?? start) - start;
		const even = Math.floor(total / chosen.length);
		let edge = start;
		chosen.forEach((item, k) => {
			item.left = edge;
			edge += even + Number(k < total % chosen.length);
			item.right = edge;
		});
		return spans;
	});
	const cuts = [...new Set([...edges, ...placed.flat().flatMap((item) => [item.left, item.right])])]
		.filter((edge) => edge >= 0)
		.sort((a, b) => a - b);
	const column = new Map(cuts.map((edge, index) => [edge, index]));
	const next = copyTable(table);
	next.grid = cuts.slice(1).map((edge, index) => twips(edge - (cuts[index] ?? 0)));
	const properties = paddedRowProperties(next);
	const at = new Map<GridCell['cell'], { col: number; end: number }>();
	placed.forEach((items, row) => {
		const cells = next.rows[row] ?? [];
		items.forEach(({ entry, left, right }) => {
			const cell = cells[entry.index];
			const col = column.get(left) ?? 0;
			const end = column.get(right) ?? col + 1;
			if (!cell) return;
			at.set(cell, { col, end });
			if (end - col > 1) cell.gridSpan = end - col;
			else delete cell.gridSpan;
			cell.widthTwips = twips(right - left);
			delete cell.widthPercent;
		});
		const entry = properties[row];
		const before = column.get(items[0]?.left ?? 0) ?? 0;
		if (!entry) return;
		if (before) entry.gridBefore = before;
		else delete entry.gridBefore;
	});
	storeRowProperties(next, properties);
	// The columns each row leaves empty after its cells, with their widths.
	if (!settleRowGaps(next)) return undefined;
	// A continuation must cover the columns of the cell it continues.
	for (let row = 1; row < next.rows.length; row++)
		for (const cell of next.rows[row] ?? []) {
			if (cell.verticalMerge !== 'continue') continue;
			const own = at.get(cell);
			const above = next.rows[row - 1]?.find((other) => at.get(other)?.col === own?.col);
			if (!own || !above || at.get(above)?.end !== own.end) return undefined;
		}
	next.widthTwips = twips(cuts.at(-1) ?? 0);
	delete next.widthPercent;
	next.layout = 'fixed';
	return tableGrid(next, { allowTrailingGaps: true }) ? next : undefined;
}
