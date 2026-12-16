// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Rebuilding a table's grid from where its cells sit. Word 16 does this after edits that move cell
// edges by different amounts in different rows (Distribute Columns on spanning cells, a column
// inserted left of a merged cell): the new grid has a column between every two neighbouring cell
// edges of any row, and each cell's `w:gridSpan` and each row's `w:gridBefore` and `w:gridAfter`
// are counted again on it.
import type { Table, TableCell } from './model';
import { paddedRowProperties, storeRowProperties } from './table-structure-cells';
import { settleRowGaps } from './table-structure-gaps';
import { twips } from './units';

/** One cell of a row, by its position in the row, with its left and right edge in twips. */
export interface PlacedCell {
	index: number;
	left: number;
	right: number;
}

/** Where a cell sits on the rebuilt grid: its first column and the column after its last. */
export interface GridPlace {
	col: number;
	end: number;
}

/** The edges of grid columns, from 0 to the table width. */
export function edgesOf(grid: readonly number[]): number[] {
	const edges = [0];
	for (const width of grid) edges.push((edges.at(-1) ?? 0) + width);
	return edges;
}

/**
 * Gives `table` (changed in place) the grid that `placed` (each row's cells and their edges)
 * describes, together with any `extraEdges`, and sets every cell's span and every row's empty
 * columns before and after it. Undefined when a row has no cells.
 */
export function regridFromEdges(
	table: Table,
	placed: readonly (readonly PlacedCell[])[],
	extraEdges: readonly number[] = [],
): Map<TableCell, GridPlace> | undefined {
	const cuts = [...new Set([0, ...extraEdges, ...placed.flat().flatMap((c) => [c.left, c.right])])]
		.filter((edge) => edge >= 0)
		.sort((a, b) => a - b);
	const column = new Map(cuts.map((edge, index) => [edge, index]));
	table.grid = cuts.slice(1).map((edge, index) => twips(edge - (cuts[index] ?? 0)));
	const properties = paddedRowProperties(table);
	const at = new Map<TableCell, GridPlace>();
	placed.forEach((items, row) => {
		const cells = table.rows[row] ?? [];
		for (const { index, left, right } of items) {
			const cell = cells[index];
			if (!cell) continue;
			const col = column.get(left) ?? 0;
			const end = column.get(right) ?? col + 1;
			at.set(cell, { col, end });
			if (end - col > 1) cell.gridSpan = end - col;
			else delete cell.gridSpan;
		}
		const entry = properties[row];
		const before = column.get(items[0]?.left ?? 0) ?? 0;
		if (!entry) return;
		if (before) entry.gridBefore = before;
		else delete entry.gridBefore;
	});
	storeRowProperties(table, properties);
	return settleRowGaps(table) ? at : undefined;
}
