// Where a selection is when a sheet view sorts the rows: collaborators see the sheet in Default, or
// in a view of their own, so a selection travels as Default's rows and is shown in the local order.
import { rangesIntersect, type CellRange } from '../address';
import type { SheetViewOrder, Worksheet } from '../model';

/** A sorted view can scatter a selection. More rows or pieces than this are left out. */
const MAX_ROWS = 1_000;
export const MAX_RUNS = 32;

/** Where an order shows each of Default's rows. Orders are replaced, never changed. */
const shownAt = new WeakMap<SheetViewOrder, Uint32Array>();

function shownRows(order: SheetViewOrder): Uint32Array {
	let rows = shownAt.get(order);
	if (!rows) {
		rows = new Uint32Array(order.sourceRows.length);
		const { row } = order.range.start;
		for (const [i, source] of order.sourceRows.entries()) rows[source - row] = row + i;
		shownAt.set(order, rows);
	}
	return rows;
}

/**
 * `range` with its rows mapped from the shown order to Default's, or back (`toDefault` false): one
 * range per run of neighbouring rows, the one with the selection's first row before the others.
 */
export function mapViewRows(
	sheet: Worksheet | undefined,
	range: CellRange,
	toDefault: boolean,
): CellRange[] {
	const order = sheet?.activeNamedView?.orders?.find((entry) =>
		rangesIntersect(entry.range, range),
	);
	if (!order) return [range];
	const { start, end } = order.range;
	const top = range.start.row;
	const bottom = range.end.row;
	// The sort only moves rows within its range, so all of them together stay where they are.
	if (top <= start.row && bottom >= end.row) return [range];
	const last = Math.min(bottom, top + MAX_ROWS - 1);
	const rowOf = (row: number): number => {
		if (row < start.row || row > end.row) return row;
		return toDefault ? order.sourceRows[row - start.row]! : shownRows(order)[row - start.row]!;
	};
	const first = rowOf(top);
	const rows: number[] = [];
	for (let row = top; row <= last; row++) rows.push(rowOf(row));
	rows.sort((a, b) => a - b);
	const runs: { from: number; to: number }[] = [];
	for (const row of rows) {
		const run = runs[runs.length - 1];
		if (run && row <= run.to + 1) run.to = row;
		else runs.push({ from: row, to: row });
	}
	const holding = runs.findIndex((run) => first >= run.from && first <= run.to);
	return [runs[holding]!, ...runs.filter((_, i) => i !== holding)]
		.slice(0, MAX_RUNS)
		.map(({ from, to }) => ({
			start: { row: from, col: range.start.col },
			end: { row: to, col: range.end.col },
		}));
}
