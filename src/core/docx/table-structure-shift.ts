// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Word's Delete Cells > Shift cells up and Insert Cells > Shift cells down: the contents of the
// selected columns move up or down the column below the selection, and the table keeps its grid
// (Word 16, Cell.Delete(wdDeleteCellsShiftUp) and Selection.InsertCells(wdInsertCellsShiftDown),
// probed through COM). The cells' own formatting stays where it is; a shift up empties the bottom
// cells and a shift down adds rows at the bottom for what falls off. Shifting cells sideways
// changes the length of the rows: Word ends the shorter ones with `gridAfter`.
import type { Paragraph, Table, TableCell } from './model';
import { tableGrid } from './table-grid';
import type { GridRect } from './table-structure-merge';
import { copyTable, emptyCell, emptyParagraph, type IdFactory } from './table-structure-cells';
import { insertRow } from './table-structure';
import { settleRowGaps } from './table-structure-gaps';

/**
 * The cell of each row from `rect.firstRow` down in each selected column, or undefined when a
 * cell there spans columns, is merged vertically or holds a table (Word moves those differently).
 */
function columnCells(table: Table, rect: GridRect): TableCell[][] | undefined {
	const grid = tableGrid(table);
	if (!grid || rect.firstCol < 0 || rect.lastCol >= grid.columns) return undefined;
	const columns: TableCell[][] = [];
	for (let col = rect.firstCol; col <= rect.lastCol; col++) {
		const cells: TableCell[] = [];
		for (let row = rect.firstRow; row < grid.rows.length; row++) {
			const entry = grid.cellAt(row, col);
			if (!entry || entry.span !== 1 || entry.cell.verticalMerge) return undefined;
			if (entry.cell.sourceBlocks?.length || entry.cell.nestedTables?.length) return undefined;
			cells.push(table.rows[row]![entry.index]!);
		}
		columns.push(cells);
	}
	return columns;
}

/** An emptied cell keeps the formatting of the paragraph it held. */
const emptied = (newId: IdFactory, cell: TableCell): Paragraph[] => [
	emptyParagraph(newId, cell.paragraphs[0]),
];

/** Delete Cells with Shift cells up: what is below the selection moves up into it. */
export function deleteCellsShiftUp(
	table: Table,
	rect: GridRect,
	newId: IdFactory,
): Table | undefined {
	const next = copyTable(table);
	const columns = columnCells(next, rect);
	if (!columns) return undefined;
	const count = rect.lastRow - rect.firstRow + 1;
	for (const cells of columns) {
		const contents = cells.map((cell) => cell.paragraphs);
		cells.forEach((cell, index) => {
			cell.paragraphs = contents[index + count] ?? emptied(newId, cell);
		});
	}
	return next;
}

/**
 * Insert Cells with Shift cells down: the selected cells and everything below them move down by
 * the selection's height; rows added at the bottom hold what moves past the last row.
 */
export function insertCellsShiftDown(
	table: Table,
	rect: GridRect,
	newId: IdFactory,
): Table | undefined {
	if (!columnCells(table, rect)) return undefined;
	const count = rect.lastRow - rect.firstRow + 1;
	let next: Table | undefined = table;
	for (let added = 0; added < count && next; added++)
		next = insertRow(next, next.rows.length - 1, 'below', newId);
	const columns = next && columnCells(next, rect);
	if (!next || !columns) return undefined;
	for (const cells of columns) {
		const contents = cells.map((cell) => cell.paragraphs);
		cells.forEach((cell, index) => {
			cell.paragraphs = index < count ? emptied(newId, cell) : contents[index - count]!;
		});
	}
	return next;
}

/** The cells of each row of `rect` that overlap its columns, as grid entries. */
function rowSelections(table: Table, rect: GridRect) {
	const grid = tableGrid(table);
	if (!grid) return undefined;
	const rows = [];
	for (let row = rect.firstRow; row <= rect.lastRow; row++) {
		const cells = (grid.rows[row] ?? []).filter(
			(entry) => entry.col <= rect.lastCol && entry.col + entry.span - 1 >= rect.firstCol,
		);
		// A vertically merged cell would come apart; Word refuses those as well.
		if (cells.some((entry) => entry.cell.verticalMerge)) return undefined;
		rows.push({ row, cells });
	}
	return rows;
}

/**
 * Delete Cells with Shift cells left: the selected cells go, the rest of each row closes up and
 * the row ends short (`gridAfter`, `wAfter`), as Word 16 saves it. A row left without cells, or a
 * vertical merge the shift would break, refuses the edit.
 */
export function deleteCellsShiftLeft(table: Table, rect: GridRect): Table | undefined {
	const rows = rowSelections(table, rect);
	if (!rows) return undefined;
	const next = copyTable(table);
	for (const { row, cells } of rows) {
		const drop = new Set(cells.map((entry) => entry.index));
		next.rows[row] = (next.rows[row] ?? []).filter((_, index) => !drop.has(index));
	}
	return settleRowGaps(next) && tableGrid(next) ? next : undefined;
}

/**
 * Insert Cells with Shift cells right: a new cell like each selected one goes before the
 * selection and the row grows; the grid gains columns at its end when a row outgrows it, and the
 * other rows leave them empty (`gridAfter`), as Word 16 saves it.
 */
export function insertCellsShiftRight(
	table: Table,
	rect: GridRect,
	newId: IdFactory,
): Table | undefined {
	const rows = rowSelections(table, rect);
	if (!rows) return undefined;
	const next = copyTable(table);
	const widths: number[] = [];
	for (const { row, cells } of rows) {
		const first = cells[0];
		const target = next.rows[row];
		if (!first || !target) return undefined;
		const added = cells.map((entry) => {
			for (let k = 0; k < entry.span; k++) widths.push(table.grid?.[entry.col + k] ?? 0);
			return emptyCell(newId, entry.cell, entry.span, entry.cell.widthTwips);
		});
		target.splice(first.index, 0, ...added);
	}
	return settleRowGaps(next, widths) && tableGrid(next) ? next : undefined;
}
