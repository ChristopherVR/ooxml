import { MAX_COL, MAX_ROW, type CellAddress } from './address';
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

/**
 * A frozen pane of `rows` and `cols` whose window starts at `first`; `start` only where it is not A1.
 * A start near the sheet's edge moves back to where one scrolling row and column fit after it.
 */
export function freezeFrom(rows: number, cols: number, first?: CellAddress): FreezePane {
	const at = (count: number, index: number | undefined, last: number) =>
		count ? Math.max(0, Math.min(index ?? 0, last - count)) : 0;
	const start = { row: at(rows, first?.row, MAX_ROW), col: at(cols, first?.col, MAX_COL) };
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
