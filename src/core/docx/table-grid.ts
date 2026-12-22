// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The grid view of a table: where each physical cell sits on the grid columns, with `gridSpan`
// widths and `vMerge` runs resolved. Structure edits (table-structure.ts) and the editor's
// row-span calculation both read tables through it.
import type { Table, TableCell } from './model';

/** One physical cell and the grid area it covers. */
export interface GridCell {
	cell: TableCell;
	/** Row index in `Table.rows`. */
	row: number;
	/** Position in that row's cell array. */
	index: number;
	/** First grid column covered. */
	col: number;
	/** Grid columns covered (`gridSpan`, at least 1). */
	span: number;
}

export interface TableGrid {
	/** Number of grid columns. */
	columns: number;
	/** The cells of each row in order. */
	rows: GridCell[][];
	/**
	 * The physical cell occupying a grid position. Looked up by binary search over the row's cells,
	 * so the grid costs memory in proportion to its cells, never to rows times grid columns.
	 */
	cellAt(row: number, col: number): GridCell | undefined;
	/**
	 * `cover[row][col]`: the physical cell occupying that grid position.
	 * @deprecated Built on first read at rows x columns cost; use `cellAt`.
	 */
	readonly cover: (GridCell | undefined)[][];
}

/**
 * The most grid columns one cell may span when a document is read. Word allows 63 columns in a
 * table; a `w:gridSpan` far past any real table would make every grid walk (layout, merges,
 * structure edits) allocate and loop over that many columns for each row.
 */
export const MAX_GRID_SPAN = 1_000;

/** The most columns Word gives a table; no edit goes past it. */
export const MAX_TABLE_COLUMNS = 63;

/** Whether an edit made `columns` grid columns out of `before`, more than a table may have. */
export const tooManyColumns = (columns: number, before: number): boolean =>
	columns > MAX_TABLE_COLUMNS && columns > before;

export const spanOf = (cell: TableCell): number => Math.max(1, cell.gridSpan ?? 1);

/** Grid columns a row covers, with those its `w:gridBefore` and `w:gridAfter` leave empty. */
export function rowColumnCount(
	table: Pick<Table, 'rows' | 'rowProperties'>,
	index: number,
): number {
	const props = table.rowProperties?.[index];
	return (
		(table.rows[index] ?? []).reduce((width, cell) => width + (cell.gridSpan ?? 1), 0) +
		(props?.gridBefore ?? 0) +
		(props?.gridAfter ?? 0)
	);
}

/** The table's grid columns: the declared grid, else its widest row. */
export function tableColumnCount(table: Pick<Table, 'grid' | 'rows' | 'rowProperties'>): number {
	return (
		table.grid?.length ?? Math.max(1, ...table.rows.map((_, index) => rowColumnCount(table, index)))
	);
}

/**
 * Lays the table out on its grid, or returns undefined when a row does not fit the grid or a
 * vertical merge continuation has no matching cell above it. Rows may leave grid columns empty
 * before and after their cells (`w:gridBefore`, `w:gridAfter`); `allowTrailingGaps` also accepts
 * a row whose `w:gridAfter` leaves fewer columns than the grid has.
 */
export function tableGrid(
	table: Table,
	{ allowTrailingGaps = false }: { allowTrailingGaps?: boolean } = {},
): TableGrid | undefined {
	const columns = table.grid?.length ?? sumSpans(table.rows[0]);
	if (!columns || !table.rows.length) return undefined;
	const rows: GridCell[][] = [];
	for (let row = 0; row < table.rows.length; row++) {
		const cells = table.rows[row] ?? [];
		// `w:gridBefore` and `w:gridAfter` leave grid columns empty around the row's cells; a row
		// that stops short without saying so leaves its trailing columns empty too (Word reads it so).
		const before = table.rowProperties?.[row]?.gridBefore ?? 0;
		const after = table.rowProperties?.[row]?.gridAfter;
		const covered = before + sumSpans(cells) + (after ?? 0);
		const short = covered < columns && (after === undefined || allowTrailingGaps);
		if (!cells.length || covered > columns || (covered < columns && !short)) return undefined;
		const placed: GridCell[] = [];
		let col = before;
		cells.forEach((cell, index) => {
			const entry: GridCell = { cell, row, index, col, span: spanOf(cell) };
			col += entry.span;
			placed.push(entry);
		});
		rows.push(placed);
	}
	const cellAt = (row: number, col: number): GridCell | undefined => {
		const cells = rows[row];
		if (!cells || col < 0 || col >= columns) return undefined;
		let low = 0;
		let high = cells.length - 1;
		while (low <= high) {
			const mid = (low + high) >> 1;
			const entry = cells[mid]!;
			if (col < entry.col) high = mid - 1;
			else if (col >= entry.col + entry.span) low = mid + 1;
			else return entry;
		}
		return undefined;
	};
	let cover: (GridCell | undefined)[][] | undefined;
	const grid: TableGrid = {
		columns,
		rows,
		cellAt,
		get cover() {
			cover ??= rows.map((cells) => {
				const line: (GridCell | undefined)[] = new Array(columns);
				for (const entry of cells) for (let k = 0; k < entry.span; k++) line[entry.col + k] = entry;
				return line;
			});
			return cover;
		},
	};
	for (const entry of rows.flat())
		if (entry.cell.verticalMerge === 'continue') {
			const above = entry.row > 0 ? cellAt(entry.row - 1, entry.col) : undefined;
			if (!above || above.col !== entry.col || above.span !== entry.span) return undefined;
			if (!above.cell.verticalMerge) return undefined;
		}
	return grid;
}

function sumSpans(cells: TableCell[] | undefined): number {
	return (cells ?? []).reduce((sum, cell) => sum + spanOf(cell), 0);
}

/** The cell that starts the vertical merge `entry` belongs to (itself when it is not merged). */
export function mergeOrigin(grid: TableGrid, entry: GridCell): GridCell {
	let current = entry;
	while (current.cell.verticalMerge === 'continue' && current.row > 0) {
		const above = grid.cellAt(current.row - 1, current.col);
		if (!above) break;
		current = above;
	}
	return current;
}

/** Rows a cell covers: 1 for an unmerged cell, more for the start of a vertical merge. */
export function rowSpanOf(grid: TableGrid, entry: GridCell): number {
	if (entry.cell.verticalMerge !== 'restart') return 1;
	let height = 1;
	while (grid.cellAt(entry.row + height, entry.col)?.cell.verticalMerge === 'continue') height++;
	return height;
}

/** The continuation cells below a merge start, top to bottom. */
export function continuationsOf(grid: TableGrid, entry: GridCell): GridCell[] {
	const found: GridCell[] = [];
	for (let r = entry.row + 1; ; r++) {
		const below = grid.cellAt(r, entry.col);
		if (below?.cell.verticalMerge !== 'continue') return found;
		found.push(below);
	}
}
