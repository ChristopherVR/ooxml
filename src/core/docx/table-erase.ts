// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Word's structural Eraser, on the table model: erasing a line between two cells merges them when
// together they form a rectangle, and a drag along a line does so for every pair of cells beside
// it. A line on the table's outside is reported back: the editor removes that border instead.
import type { Table } from './model';
import type { DrawCellRef } from './table-draw';
import { mergeOrigin, rowSpanOf, tableGrid, type GridCell, type TableGrid } from './table-grid';
import { copyTable, type IdFactory } from './table-structure-cells';
import { mergeCellsIn, type GridRect } from './table-structure-merge';

/** A cell side the Eraser touched; `fraction` is where along that side (0 to 1). */
export interface ErasedEdge extends DrawCellRef {
	side: 'top' | 'bottom' | 'left' | 'right';
	fraction?: number;
}

export type EraseOutcome =
	| { kind: 'merged'; table: Table }
	/** Only outer lines were touched: the editor removes the borders of these sides instead. */
	| { kind: 'outer'; edges: ErasedEdge[] }
	/** The two cells beside the line do not make a rectangle (or cannot be merged). */
	| { kind: 'refused' };

/** The two grid positions on either side of an inner line. */
interface Beside {
	a: { row: number; col: number };
	b: { row: number; col: number };
	vertical: boolean;
}

const rectOf = (grid: TableGrid, cell: GridCell): GridRect => ({
	firstRow: cell.row,
	lastRow: cell.row + rowSpanOf(grid, cell) - 1,
	firstCol: cell.col,
	lastCol: cell.col + cell.span - 1,
});

/** How far along a side of `length` grid positions a fraction lies. */
const stepAlong = (fraction: number | undefined, length: number): number => {
	const along = fraction !== undefined && Number.isFinite(fraction) ? fraction : 0.5;
	return Math.min(length - 1, Math.max(0, Math.floor(along * length)));
};

/** What lies beside the touched side, or `outer` when nothing does. */
function besideEdge(grid: TableGrid, edge: ErasedEdge): Beside | 'outer' | undefined {
	const entry = grid.rows[edge.row]?.[edge.index];
	if (!entry) return undefined;
	const own = rectOf(grid, mergeOrigin(grid, entry));
	if (edge.side === 'left' || edge.side === 'right') {
		const col = edge.side === 'left' ? own.firstCol : own.lastCol + 1;
		const row = own.firstRow + stepAlong(edge.fraction, own.lastRow - own.firstRow + 1);
		// A row that starts after, or stops before, the table's edge has its outer line there.
		if (!grid.cellAt(row, col - 1) || !grid.cellAt(row, col)) return 'outer';
		return { a: { row, col: col - 1 }, b: { row, col }, vertical: true };
	}
	const row = edge.side === 'top' ? own.firstRow : own.lastRow + 1;
	const col = own.firstCol + stepAlong(edge.fraction, own.lastCol - own.firstCol + 1);
	if (!grid.cellAt(row - 1, col) || !grid.cellAt(row, col)) return 'outer';
	return { a: { row: row - 1, col }, b: { row, col }, vertical: false };
}

/** Merges the cells beside an inner line of `table`; false when nothing changed. */
function eraseBetween(table: Table, line: Beside, newId: IdFactory): boolean {
	const grid = tableGrid(table);
	const a = grid?.cellAt(line.a.row, line.a.col);
	const b = grid?.cellAt(line.b.row, line.b.col);
	if (!grid || !a || !b) return false;
	const [first, second] = [mergeOrigin(grid, a), mergeOrigin(grid, b)];
	if (first === second) return false;
	const [ra, rb] = [rectOf(grid, first), rectOf(grid, second)];
	const aligned = line.vertical
		? ra.firstRow === rb.firstRow && ra.lastRow === rb.lastRow
		: ra.firstCol === rb.firstCol && ra.lastCol === rb.lastCol;
	if (!aligned) return false;
	return mergeCellsIn(
		table,
		{
			firstRow: Math.min(ra.firstRow, rb.firstRow),
			lastRow: Math.max(ra.lastRow, rb.lastRow),
			firstCol: Math.min(ra.firstCol, rb.firstCol),
			lastCol: Math.max(ra.lastCol, rb.lastCol),
		},
		newId,
	);
}

/**
 * What erasing cell sides does: merges the cells on either side of each inner line when they form
 * a rectangle together (the lines that cannot go stay), reports outer lines when no cell merged,
 * or refuses.
 */
export function eraseTableEdges(
	table: Table,
	edges: readonly ErasedEdge[],
	newId: IdFactory,
): EraseOutcome {
	const grid = tableGrid(table);
	if (!grid) return { kind: 'refused' };
	const outer: ErasedEdge[] = [];
	const inner: Beside[] = [];
	for (const edge of edges) {
		const beside = besideEdge(grid, edge);
		if (beside === 'outer') outer.push(edge);
		else if (beside) inner.push(beside);
	}
	// A merge keeps the grid's rows and columns, so the lines found before it stay where they are.
	if (inner.length) {
		const next = copyTable(table);
		let merged = false;
		for (const line of inner) merged = eraseBetween(next, line, newId) || merged;
		if (merged) return { kind: 'merged', table: next };
	}
	return outer.length ? { kind: 'outer', edges: outer } : { kind: 'refused' };
}

/** `eraseTableEdges` for one side of one cell. */
export const eraseTableEdge = (table: Table, edge: ErasedEdge, newId: IdFactory): EraseOutcome =>
	eraseTableEdges(table, [edge], newId);
