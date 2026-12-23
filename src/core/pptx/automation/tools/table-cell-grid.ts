import type { TablePptxElement } from '../../index';
import { mergeTableCells, splitTableCell } from '../../editor/render/table-split';
import { tableCellAt } from './table-cell-format';

export interface TableCellGridParams {
	action: 'mergeCells' | 'splitCell';
	/** The first cell of the area to merge, or the cell to split. */
	row?: number | undefined;
	col?: number | undefined;
	/** The rows and columns to merge, or to split the cell into. */
	rowCount?: number | undefined;
	columnCount?: number | undefined;
}

/** Merges an area of cells or splits one. Returns whether the table changed. */
export function editCellGrid(table: TablePptxElement, params: TableCellGridParams): boolean {
	const { action, row, col, rowCount = 1, columnCount = 1 } = params;
	if (!table.tableData || row === undefined || col === undefined)
		throw new Error(`Action '${action}' needs 'row' and 'col'.`);
	tableCellAt(table.tableData, row, col);
	const edit = action === 'mergeCells' ? mergeTableCells : splitTableCell;
	const edited = edit(table, row, col, rowCount, columnCount);
	if (typeof edited === 'string') throw new Error(`${edited}.`);
	const changed = edited !== table;
	Object.assign(table, edited);
	return changed;
}
