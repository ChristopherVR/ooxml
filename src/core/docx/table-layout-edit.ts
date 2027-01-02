import { fixedTableGrid } from './fixed-grid';
import { OUTER_STROKES_TWIPS } from './fixed-grid-spacing';
import type { Table } from './model';
import { newTableGridWidths, tableColumnCount } from './table-defaults';
import { setTableGridWidths } from './table-properties-edit';
import { spacingAdditions, tableCellSpacing } from './cell-spacing';
import type { TableStyleCatalog } from './table-model';
import { widthFraction } from './table-width';
import { twips, type Twips } from './units';

export type TableAutoFit = 'contents' | 'window' | 'fixed';

/** AutoFit uses the same preferred-width inputs as the print layout engine. */
export function autoFitTable(table: Table, mode: TableAutoFit): Table {
	const next = structuredClone(table);
	next.layout = mode === 'fixed' ? 'fixed' : 'autofit';
	if (mode !== 'fixed') {
		delete next.widthTwips;
		delete next.widthPercent;
		if (mode === 'window') next.widthPercent = 1;
		for (const row of next.rows)
			for (const cell of row) {
				delete cell.widthTwips;
				delete cell.widthPercent;
			}
	}
	return next;
}

/** Word lays the columns of a saved grid out in proportion when the table has a share of the text. */
function fittedToShare(grid: Twips[] | undefined, width: number): Twips[] | undefined {
	const total = grid?.reduce((sum, value) => sum + value, 0);
	if (!total || !width || Math.abs(width / total - 1) < 0.01) return grid;
	return grid!.map((value) => twips(Math.round((value * width) / total)));
}

/**
 * Sets the selected grid columns to a width, or divides their existing total evenly. Starts from the
 * columns as they are laid out, which the other ones keep (Word 16, `Column.Width`), and writes
 * every cell: a fixed-layout table is sized from its cells, so one that disagreed with the grid
 * would change the width that was asked for. `drawn` has the columns on the page; without a page the
 * stored ones count, fitted to the table's own width.
 */
export function resizeTableColumns(
	table: Table,
	first: number,
	last: number,
	contentWidthTwips: number,
	width?: number,
	styles?: TableStyleCatalog,
	drawn?: readonly number[],
): Table {
	const fallback = table.widthTwips ?? contentWidthTwips * (table.widthPercent ?? 1);
	const space = tableCellSpacing(table, styles)?.[0] ?? 0;
	const sized: Table =
		table.widthTwips || table.widthPercent ? { ...table, layout: 'fixed' } : table;
	const laidOut =
		drawn?.length === tableColumnCount(table)
			? drawn.map(twips)
			: fittedToShare(
					fixedTableGrid(sized, contentWidthTwips, space),
					(widthFraction(table.widthPercent) ?? 0) * (contentWidthTwips - OUTER_STROKES_TWIPS),
				);
	const columns = newTableGridWidths(laidOut ? { ...table, grid: laidOut } : table, fallback);
	// The widths of the cells: the grid without the first row's cell spacing.
	const added = space ? spacingAdditions(columns.length, space) : [];
	const grid = columns.map((value, col) => Math.max(1, value - (added[col] ?? 0)));
	const selected = grid.slice(first, last + 1);
	if (first < 0 || last >= grid.length || !selected.length) return table;
	const total = selected.reduce((sum, value) => sum + value, 0);
	const even = Math.floor(total / selected.length);
	for (let col = first; col <= last; col++)
		grid[col] = width ?? Math.max(1, even + Number(col - first < total % selected.length));
	for (const [col, value] of added.entries()) grid[col] = grid[col]! + value;
	const next = setTableGridWidths(table, grid, undefined, styles);
	next.widthTwips = twips(grid.reduce((sum, value) => sum + value, 0));
	delete next.widthPercent;
	next.layout = 'fixed';
	return next;
}

export function resizeTableRows(
	table: Table,
	first: number,
	last: number,
	measured: readonly number[],
	height?: number,
): Table {
	const next = { ...table };
	const selected = measured.slice(first, last + 1);
	if (first < 0 || last >= table.rows.length || !selected.length) return table;
	const total = selected.reduce((sum, value) => sum + value, 0);
	const even = Math.floor(total / selected.length);
	next.rowProperties = table.rows.map((_, index) => {
		const previous = table.rowProperties?.[index] ?? {};
		if (index < first || index > last) return previous;
		return {
			...previous,
			heightTwips: twips(height ?? even + Number(index - first < total % selected.length)),
			heightRule: 'atLeast',
		};
	});
	return next;
}

/** Header rows must start at the first row or continue the existing header group. */
export function canRepeatTableRows(table: Table, first: number, last: number): boolean {
	return (
		first >= 0 &&
		first <= last &&
		last < table.rows.length &&
		Array.from({ length: first }, (_, index) => table.rowProperties?.[index]?.header).every(Boolean)
	);
}

export function repeatTableRows(table: Table, first: number, last: number): Table {
	if (!canRepeatTableRows(table, first, last)) return table;
	const enable = Array.from({ length: last - first + 1 }, (_, i) => i + first).some(
		(index) => !table.rowProperties?.[index]?.header,
	);
	return {
		...table,
		rowProperties: table.rows.map((_, index) => {
			const previous = table.rowProperties?.[index] ?? {};
			return index >= first && (index <= last || (!enable && previous.header))
				? { ...previous, header: enable }
				: previous;
		}),
	};
}
