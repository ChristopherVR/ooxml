// Split Cells for the merge-aware table commands: one cell into a grid, or a selection of cells,
// either each on its own or merged first ("Merge cells before split"), as Word 16 does.
import {
	closeRect,
	mergeCells,
	rowSpanOf,
	splitCell,
	tableGrid,
	type GridRect,
	type IdFactory,
} from 'ooxml-core/docx/ui';
import type { Table } from 'ooxml-core/docx';

export interface Split {
	rows: number;
	columns: number;
	/** Split Cells on several cells: merge them first (Word's default) or split each one. */
	merge?: boolean;
	/** Writer keeps a cell's paragraphs together even across a column split. */
	keepParagraphsInFirstCell?: boolean;
}

/** What the split needs to know of the selection: the table and the cells it touches. */
export interface SplitSelection {
	skeleton: Table;
	/** Each selected cell by its row and index in the row. */
	cells: readonly { row: number; index: number }[];
	mergeRect: GridRect;
}

/** The table after the split, or undefined when Word would refuse it. */
export function splitSelection(
	selection: SplitSelection,
	size: Split,
	newId: IdFactory,
): Table | undefined {
	const { skeleton, cells } = selection;
	const only = cells.length === 1 ? cells[0] : undefined;
	if (only) return splitCell(skeleton, only.row, only.index, size.rows, size.columns, newId, size);
	if (cells.length < 2) return undefined;
	if (size.merge !== false) {
		const closed = closeRect(skeleton, selection.mergeRect);
		const merged = closed && mergeCells(skeleton, closed, newId);
		const grid = merged && tableGrid(merged);
		const origin = closed && grid?.cellAt(closed.firstRow, closed.firstCol);
		if (!merged || !closed || !origin) return undefined;
		return splitCell(merged, closed.firstRow, origin.index, size.rows, size.columns, newId);
	}
	// Each cell on its own, from the last: an earlier cell's row and index stay where they were.
	let table: Table | undefined = skeleton;
	const order = [...cells].sort((a, b) => b.row - a.row || b.index - a.index);
	for (const cell of order) {
		table = table && splitCell(table, cell.row, cell.index, size.rows, size.columns, newId);
		if (!table) return undefined;
	}
	return table;
}

/** The size the Split Cells dialog starts from, or undefined when nothing can be split. */
export function splitDimensions(selection: SplitSelection): Split | undefined {
	const grid = tableGrid(selection.skeleton);
	if (!grid) return undefined;
	if (selection.cells.length > 1) {
		const { firstRow, lastRow, firstCol, lastCol } = selection.mergeRect;
		return { rows: lastRow - firstRow + 1, columns: lastCol - firstCol + 1, merge: true };
	}
	const only = selection.cells[0];
	const entry = only && grid.rows[only.row]?.[only.index];
	if (!entry) return undefined;
	const rows = rowSpanOf(grid, entry);
	return { rows, columns: entry.span > 1 || rows > 1 ? entry.span : 2 };
}
