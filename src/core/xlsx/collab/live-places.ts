// Selections and scroll positions after rows and columns moved: they go with their cells.
import { type CellAddress, type CellRange, MAX_COL, MAX_ROW } from '../address';
import { type AxisShift, shiftIndexClamped, shiftRange } from '../edit/range-math';
import { shiftViewFreeze } from '../edit/view-state';
import { windowViewsOf } from '../freeze';
import type { SheetView, Worksheet } from '../model';
import type { Selection } from '../ui/context';

const MAX = { row: MAX_ROW, col: MAX_COL };

/** A cell after the shifts; the one that took its place when it was deleted. */
export function movePlace(place: CellAddress, shifts: readonly AxisShift[]): CellAddress {
	let { row, col } = place;
	for (const shift of shifts)
		if (shift.axis === 'row') row = shiftIndexClamped(row, shift);
		else col = shiftIndexClamped(col, shift);
	return { row, col };
}

function moveRange(range: CellRange, shifts: readonly AxisShift[]): CellRange | undefined {
	let out: CellRange | undefined = range;
	for (const shift of shifts) {
		const { axis } = shift;
		// Whole rows stay whole when columns move, and the other way round.
		if (!out || (out.start[axis] === 0 && out.end[axis] === MAX[axis])) continue;
		out = shiftRange(out, shift);
	}
	return out;
}

const holds = ({ start, end }: CellRange, { row, col }: CellAddress) =>
	row >= start.row && row <= end.row && col >= start.col && col <= end.col;

function moveRanges(ranges: readonly CellRange[], shifts: readonly AxisShift[]) {
	return ranges.flatMap((range) => moveRange(range, shifts) ?? []);
}

/** The same cells selected after the shifts. A selected drawing is found by the caller. */
export function moveSelection(selection: Selection, shifts: readonly AxisShift[]): Selection {
	const active = movePlace(selection.active, shifts);
	const anchor = movePlace(selection.anchor, shifts);
	const ranges = moveRanges(selection.ranges, shifts);
	const isInside = ranges.some((range) => holds(range, active));
	return {
		...selection,
		active,
		anchor,
		ranges: isInside ? ranges : [{ start: active, end: active }],
	};
}

function moveView(view: SheetView, shifts: readonly AxisShift[]): void {
	if (view.topLeft) view.topLeft = movePlace(view.topLeft, shifts);
	const { selection } = view;
	if (!selection) return;
	const active = movePlace(selection.active, shifts);
	const ranges = moveRanges(selection.ranges, shifts);
	view.selection = {
		active,
		ranges: ranges.some((range) => holds(range, active))
			? ranges
			: [{ start: active, end: active }],
	};
}

/** The places every window has on `sheet`. The panes of the first window come from the file. */
export function moveViews(sheet: Worksheet, shifts: readonly AxisShift[]): void {
	if (!shifts.length) return;
	moveView(sheet.view, shifts);
	for (const { view } of windowViewsOf(sheet)) {
		moveView(view, shifts);
		for (const shift of shifts) shiftViewFreeze(view, shift);
	}
}
