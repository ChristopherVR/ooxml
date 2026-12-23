// The frozen panes of the further windows of a workbook (View > New Window). Such a window owns its
// views and their edits are no undo steps, but rows and columns inserted or deleted move its panes
// with their cells, as they move the pane of the first window. So the shift finds these views here,
// and the undo step of the edit keeps what it moved.
import type { FreezePane, SheetView, Workbook, Worksheet } from '../model';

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
