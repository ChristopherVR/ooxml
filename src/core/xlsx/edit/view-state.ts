// Changes to one sheet view, without history: the edit session applies them to the first window's
// view (`Worksheet.view`) inside an undo step, a further window (`ui/window-views.ts`) to its own.
import type { CellAddress } from '../address';
import { freezeEdges, freezeFrom } from '../freeze';
import type { FreezePane, SheetView, SplitPane } from '../model';
import { applyViewState, type ViewStatePatch } from '../view-zoom';
import type { AxisShift } from './range-math';

/** The pane a freeze request makes; undefined when it freezes nothing. */
export function normalFreeze(freeze: FreezePane | undefined): FreezePane | undefined {
	return freeze && (freeze.rows > 0 || freeze.cols > 0)
		? freezeFrom(Math.max(0, freeze.rows), Math.max(0, freeze.cols), freeze.start)
		: undefined;
}

/** The split a request makes; undefined when neither bar is left. */
export function normalSplit(split: SplitPane | undefined): SplitPane | undefined {
	return split && (split.x > 0 || split.y > 0)
		? { ...split, x: Math.max(0, Math.round(split.x)), y: Math.max(0, Math.round(split.y)) }
		: undefined;
}

/** Freezes (or unfreezes) `view`. Freeze Panes and Split exclude each other, as in Excel. */
export function putFreeze(view: SheetView, next: FreezePane | undefined): void {
	if (next) {
		delete view.split;
		view.freeze = next;
	} else delete view.freeze;
}

/** Splits `view` (or removes its split); a split removes any frozen pane, as in Excel. */
export function putSplit(
	view: SheetView,
	next: SplitPane | undefined,
	topLeft?: CellAddress,
): void {
	if (next) {
		delete view.freeze;
		view.split = structuredClone(next);
		if (topLeft) view.topLeft = { ...topLeft };
	} else delete view.split;
}

/** `view` with `patch` applied. Each view mode keeps its own zoom: leaving one stores it. */
export function patchedView(current: SheetView, patch: Partial<SheetView>): SheetView {
	const view = { ...current, ...structuredClone(patch) } as SheetView;
	if ('mode' in patch) {
		view.mode = current.mode;
		view.zoom = current.zoom;
		if (current.otherZooms) view.otherZooms = { ...current.otherZooms };
		applyViewState(view, { mode: patch.mode });
	}
	for (const key of Object.keys(view) as (keyof SheetView)[])
		if (view[key] === undefined) delete view[key];
	if (patch.zoom !== undefined) applyViewState(view, { zoom: patch.zoom });
	return view;
}

/** `view` with another zoom or mode, or undefined when nothing changes. */
export function viewWithState(current: SheetView, patch: ViewStatePatch): SheetView | undefined {
	const next = structuredClone(current);
	applyViewState(next, patch);
	return JSON.stringify(next) === JSON.stringify(current) ? undefined : next;
}

/** Moves the frozen pane of `view` with rows or columns inserted or deleted on its sheet. */
export function shiftViewFreeze(view: SheetView, shift: AxisShift): void {
	const { freeze } = view;
	if (!freeze) return;
	const rows = shift.axis === 'row';
	const key = rows ? 'rows' : 'cols';
	const frozen = freeze[key];
	const edges = freezeEdges(freeze);
	const end = rows ? edges.bottom : edges.right;
	if (!frozen || shift.at >= end) return;
	// The window keeps its first cell and the boundary its place among the cells, so the pane grows
	// and shrinks with everything inserted or deleted before the boundary, also above the window. One
	// row or column stays frozen (measured in Excel 16, `excel-view-behaviour.json`).
	const change = shift.count > 0 ? shift.count : Math.max(shift.count, shift.at - end);
	const next = { rows: freeze.rows, cols: freeze.cols, [key]: Math.max(1, frozen + change) };
	view.freeze = freezeFrom(next.rows, next.cols, freeze.start);
}
