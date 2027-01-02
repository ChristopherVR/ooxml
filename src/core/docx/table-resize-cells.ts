// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Moving the border of the selected cells only: the cells of other rows stay where they are, so the
// table gets more grid columns. What Word 16 makes of it was recorded with `Cells.SetWidth` on a
// selection (`__fixtures__/table-column-edits/word-widths*.json`): every row goes by its own cells,
// merges whose cells no longer line up come apart, a set table width grows with its longest row and
// a percentage stays.
import { spacingAdditions, tableCellSpacing } from './cell-spacing';
import type { Table } from './model';
import { tableGrid, tooManyColumns, type GridCell } from './table-grid';
import type { TableStyleCatalog } from './table-model';
import { edgesOf, regridFromEdges } from './table-regrid';
import {
	linesOf,
	NARROWEST_COLUMN_TWIPS,
	snappedLine,
	WIDEST_TWIPS,
	type ColumnEdgeMove,
	type MovedColumnEdge,
} from './table-resize';
import { separateMisalignedMerges } from './table-structure';
import { copyTable } from './table-structure-cells';
import { twips } from './units';

export interface CellEdgeMove extends Omit<ColumnEdgeMove, 'keepGrid'> {
	/** The rows whose cells' border at `edge` moves. */
	rows: ReadonlySet<number>;
}

const MODEL_OPTIONS = { allowTrailingGaps: true };

/** The rows that move, each with its cell before the border. */
function movingCells(rows: readonly GridCell[][], { rows: chosen, edge }: CellEdgeMove) {
	return rows.flatMap((cells, row) => {
		const at = chosen.has(row) ? cells.findIndex(({ col, span }) => col + span === edge) : -1;
		return at < 0 ? [] : [{ cells, at }];
	});
}

function read(table: Table, move: CellEdgeMove) {
	const layout = tableGrid(table, MODEL_OPTIONS);
	const lines = layout && linesOf(table, layout, move.widths);
	if (!layout || !lines) return undefined;
	const moving = movingCells(layout.rows, move);
	return moving.length ? { layout, lines, moving } : undefined;
}

/** How far a drag by `deltaTwips` really takes the border of those cells, for the guide line. */
export function cellEdgeTravel(table: Table, move: CellEdgeMove): number | undefined {
	const found = read(table, move);
	if (!found) return undefined;
	const { lines, moving } = found;
	const { edge, mode, minTwips = NARROWEST_COLUMN_TWIPS } = move;
	const room = ({ col, span }: GridCell) => {
		const width = lines[col + span]! - lines[col]!;
		return width - Math.min(minTwips, width);
	};
	let low = -Infinity;
	let high = Infinity;
	for (const { cells, at } of moving) {
		const beyond = cells.slice(at + 1);
		low = Math.max(low, -room(cells[at]!));
		const end = beyond.at(-1) ?? cells[at]!;
		high = Math.min(
			high,
			!beyond.length || mode === 'table'
				? Math.max(0, WIDEST_TWIPS - lines[end.col + end.span]!)
				: mode === 'neighbour'
					? room(beyond[0]!)
					: beyond.reduce((sum, cell) => sum + room(cell), 0),
		);
	}
	const within = (delta: number) => Math.min(high, Math.max(low, delta)) || 0;
	const delta = Math.round(within(move.deltaTwips));
	if (mode !== 'neighbour' || !delta) return delta;
	const at = lines[edge]!;
	// The border can also go back in line with that of the other rows.
	return within(snappedLine(lines, move, at + delta) - at);
}

/** Moves the border of the cells in `rows`; undefined when there is none or nothing would move. */
export function moveCellEdge(
	table: Table,
	move: CellEdgeMove,
	styles?: TableStyleCatalog,
): MovedColumnEdge | undefined {
	const delta = cellEdgeTravel(table, move);
	const found = read(table, move);
	if (!delta || !found) return undefined;
	const { layout, lines, moving } = found;
	const { mode } = move;
	const next = copyTable(table);
	const space = tableCellSpacing(table, styles)?.[0] ?? 0;
	const added = edgesOf(space ? spacingAdditions(layout.columns, space) : lines.slice(1).fill(0));
	const placed = layout.rows.map((cells) => {
		const at = moving.find((row) => row.cells === cells)?.at ?? cells.length;
		const from = lines[move.edge]!;
		const last = cells.at(-1);
		const end = last ? lines[last.col + last.span]! : 0;
		const beyond = cells.length - 1 - at;
		/** Where the right edge of cell `k` goes. */
		const edgeAfter = (k: number): number => {
			const line = lines[cells[k]!.col + cells[k]!.span]!;
			if (k < at) return line;
			if (k === at || mode === 'table') return line + delta;
			if (mode === 'neighbour') return line;
			const to = from + delta;
			return mode === 'even'
				? Math.round(to + ((end - to) * (k - at)) / beyond)
				: Math.round(to + ((line - from) * (end - to)) / Math.max(1, end - from));
		};
		return cells.map(({ row, index, col, span }, k) => {
			const left = k ? edgeAfter(k - 1) : lines[col]!;
			const right = edgeAfter(k);
			const cell = next.rows[row]![index]!;
			cell.widthTwips = twips(Math.max(1, right - left - (added[col + span]! - added[col]!)));
			delete cell.widthPercent;
			return { index, left, right };
		});
	});
	if (!regridFromEdges(next, placed)) return undefined;
	separateMisalignedMerges(next);
	const grid = tableGrid(next, MODEL_OPTIONS);
	if (!grid || tooManyColumns(grid.columns, layout.columns)) return undefined;
	const grown = edgesOf(next.grid ?? []).at(-1)! - lines.at(-1)!;
	if (table.widthTwips) next.widthTwips = twips(Math.max(1, table.widthTwips + grown));
	return { table: next, regridded: true, movedTwips: delta };
}
