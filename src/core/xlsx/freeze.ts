import type { CellAddress } from './address';
import type { FreezePane, SheetView } from './model';

/** The absolute edges of a frozen pane: the first frozen row and column, and the first scrolling ones. */
export function freezeEdges(freeze: FreezePane | undefined): {
	top: number;
	left: number;
	bottom: number;
	right: number;
} {
	const rows = Math.max(0, freeze?.rows ?? 0);
	const cols = Math.max(0, freeze?.cols ?? 0);
	const top = rows ? (freeze?.start?.row ?? 0) : 0;
	const left = cols ? (freeze?.start?.col ?? 0) : 0;
	return { top, left, bottom: top + rows, right: left + cols };
}

/** A frozen pane of `rows` and `cols` whose window starts at `first`; `start` only where it is not A1. */
export function freezeFrom(rows: number, cols: number, first?: CellAddress): FreezePane {
	const start = { row: rows ? (first?.row ?? 0) : 0, col: cols ? (first?.col ?? 0) : 0 };
	return { rows, cols, ...(start.row || start.col ? { start } : {}) };
}

/**
 * The top-left cell of the whole window (`sheetView/@topLeftCell`) of a pane that does not start at
 * A1. An axis without frozen cells scrolls with the main pane, so it shows that pane's position.
 */
export function freezeOrigin(view: SheetView): CellAddress | undefined {
	const { freeze, topLeft } = view;
	if (!freeze?.start) return undefined;
	return {
		row: freeze.rows ? freeze.start.row : (topLeft?.row ?? 0),
		col: freeze.cols ? freeze.start.col : (topLeft?.col ?? 0),
	};
}
