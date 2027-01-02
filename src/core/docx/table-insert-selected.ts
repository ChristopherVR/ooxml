// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Insert Above, Below, Left and Right with several cells selected: Word 16 adds as many rows or
// columns as are selected. `__fixtures__/table-column-edits/word-selected*.json` holds what it made of
// random tables, and table-column-edits.test.ts checks them.
import type { Table } from './model';
import { rowSpanOf, tableGrid, type GridCell, type TableGrid } from './table-grid';
import { insertColumn, insertRow } from './table-structure';
import type { IdFactory } from './table-structure-cells';

/** A cell by its row and its position in the row; a merged one by where it starts. */
export interface CellPlace {
	row: number;
	index: number;
}

interface SelectedCell {
	entry: GridCell;
	/** The last row the cell is in. */
	end: number;
}

function selectedCells(grid: TableGrid, places: readonly CellPlace[]): SelectedCell[] {
	return places.flatMap(({ row, index }) => {
		const entry = grid.rows[row]?.[index];
		return entry ? { entry, end: row + rowSpanOf(grid, entry) - 1 } : [];
	});
}

/**
 * Inserts as many rows as `places` are in. Cells of one row count with all their rows when every
 * one of them is merged with those below (not with the `cursor` in it, which is in its first row);
 * of cells in several rows, the last row is the one where the lowest cells start.
 */
export function insertSelectedRows(
	table: Table,
	places: readonly CellPlace[],
	where: 'above' | 'below',
	newId: IdFactory,
	cursor = false,
): Table | undefined {
	const grid = tableGrid(table);
	const cells = grid ? selectedCells(grid, places) : [];
	if (!cells.length) return undefined;
	const starts = cells.map(({ entry }) => entry.row);
	const first = Math.min(...starts);
	let last = Math.max(...starts);
	if (last === first && !cursor) last = Math.min(...cells.map(({ end }) => end));
	return insertRow(
		table,
		where === 'above' ? first : last,
		where,
		newId,
		cursor ? 1 : last - first + 1,
	);
}

/**
 * Inserts as many columns as the row with the most of `places` has of them, beside the first or the
 * last of those. A cell merged over several rows counts in each.
 */
export function insertSelectedColumns(
	table: Table,
	places: readonly CellPlace[],
	where: 'left' | 'right',
	newId: IdFactory,
): Table | undefined {
	const grid = tableGrid(table);
	const cells = grid ? selectedCells(grid, places) : [];
	const rows = new Map<number, number[]>();
	for (const { entry, end } of cells)
		for (let row = entry.row; row <= end; row++)
			rows.set(row, [...(rows.get(row) ?? []), entry.col]);
	let widest: { row: number; columns: number[] } | undefined;
	for (const [row, columns] of [...rows].sort(([a], [b]) => a - b))
		if (columns.length > (widest?.columns.length ?? 0)) widest = { row, columns };
	if (!widest) return undefined;
	const { row, columns } = widest;
	const beside = where === 'left' ? Math.min(...columns) : Math.max(...columns);
	return insertColumn(table, beside, where, newId, row, columns.length);
}
