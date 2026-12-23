import { MAX_COL, MAX_ROW, type CellAddress } from './address';
import type { FreezePane, SheetView, Workbook, Worksheet } from './model';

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

// The frozen panes of the further windows of a workbook (View > New Window). Such a window owns its
// views and their edits are no undo steps, but rows and columns inserted or deleted move its panes
// with their cells, as they move the pane of the first window. So the shift finds these views here,
// and the undo step of the edit keeps what it moved.

/** What a further window shows of one sheet. */
export interface WindowView {
	view: SheetView;
}

/** What an edit did to one pane. */
export interface PaneMove {
	readonly window: WindowView;
	readonly before: FreezePane | undefined;
	readonly after: FreezePane | undefined;
}

const views = new WeakMap<Worksheet, Set<WindowView>>();

/** Lets the edits of `sheet` move the pane of a further window; returns how to end that. */
export function addWindowView(sheet: Worksheet, window: WindowView): () => void {
	const known = views.get(sheet) ?? new Set();
	views.set(sheet, known.add(window));
	return () => known.delete(window);
}

export const windowViewsOf = (sheet: Worksheet): Iterable<WindowView> => views.get(sheet) ?? [];

/** The panes now, to compare with after an edit (which replaces a pane, never changes one). */
export function windowPanes(workbook: Workbook): Map<WindowView, FreezePane | undefined> {
	const panes = new Map<WindowView, FreezePane | undefined>();
	for (const sheet of workbook.sheets)
		for (const window of windowViewsOf(sheet)) panes.set(window, window.view.freeze);
	return panes;
}

export const paneMoves = (panes: ReadonlyMap<WindowView, FreezePane | undefined>): PaneMove[] =>
	[...panes].flatMap(([window, before]) => {
		const after = window.view.freeze;
		return after === before ? [] : [{ window, before, after }];
	});

/** Undoes or redoes the moves of one edit. A pane its user changed since then stays as it is. */
export function movePanes(moves: readonly PaneMove[], to: 'before' | 'after'): void {
	const from = to === 'before' ? 'after' : 'before';
	for (const move of to === 'before' ? [...moves].reverse() : moves) {
		const { view } = move.window;
		if (JSON.stringify(view.freeze) !== JSON.stringify(move[from])) continue;
		if (move[to]) view.freeze = move[to];
		else delete view.freeze;
	}
}

/** The panes the step of a change moved, for the undo of a shared workbook. */
export const movedPanes = new WeakMap<object, readonly PaneMove[]>();
