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
	const key = shift.axis === 'row' ? 'rows' : 'cols';
	const frozen = freeze[key];
	const edges = freezeEdges(freeze);
	const from = shift.axis === 'row' ? edges.top : edges.left;
	if (shift.at >= from + frozen) return;
	// Cells inserted or deleted before a pane that starts further down move the pane with its cells.
	const removed = shift.count < 0 ? shift.at - shift.count : shift.at;
	const before =
		shift.at >= from ? 0 : shift.count > 0 ? shift.count : shift.at - Math.min(removed, from);
	const inside =
		shift.count > 0
			? shift.at >= from
				? shift.count
				: 0
			: Math.max(shift.at, from) - Math.max(from, Math.min(removed, from + frozen));
	const next = { rows: freeze.rows, cols: freeze.cols, [key]: frozen + inside };
	view.freeze = freezeFrom(next.rows, next.cols, {
		row: edges.top + (shift.axis === 'row' ? before : 0),
		col: edges.left + (shift.axis === 'row' ? 0 : before),
	});
}
