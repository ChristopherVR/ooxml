// Moves the saved sorts (`sortState`) of a sheet, its auto-filter and its tables for a row or
// column insert or delete, so Data > Reapply keeps reading the columns the sort was made on.
// Measured against Excel (`__fixtures__/excel-structural-shifts.json`): every reference of the
// state moves like a range; a level whose column was deleted is dropped; a state left without
// levels, or whose data rows were all deleted, is dropped.
import type { CellRange } from '../address';
import { getCell, isEmptyCell } from '../cells';
import type { Table, Worksheet } from '../model';
import type { SortState } from '../model-sort';

type MoveRange = (range: CellRange) => CellRange | undefined;

/** Whether a header row sits directly above `range`, which a top-to-bottom sort leaves out. */
function headerAbove(sheet: Worksheet, state: SortState, header: boolean | undefined): boolean {
	if (state.columnSort || state.range.start.row === 0) return false;
	if (header !== undefined) return header;
	const row = state.range.start.row - 1;
	for (let col = state.range.start.col; col <= state.range.end.col; col++) {
		const cell = getCell(sheet, row, col);
		if (cell && !isEmptyCell(cell)) return true;
	}
	return false;
}

/**
 * The state after the shift, or undefined when it no longer applies. Excel keeps the header row
 * with the data range it was sorted with: deleting the header row leaves the state starting at the
 * first data row rather than one row higher (`header` says whether the sort had one).
 */
export function shiftSortState(
	sheet: Worksheet,
	state: SortState,
	moveRange: MoveRange,
	header?: boolean,
): SortState | undefined {
	let range: CellRange | undefined;
	if (headerAbove(sheet, state, header)) {
		const withHeader = moveRange({
			start: { row: state.range.start.row - 1, col: state.range.start.col },
			end: state.range.end,
		});
		if (withHeader && withHeader.start.row < withHeader.end.row)
			range = {
				start: { row: withHeader.start.row + 1, col: withHeader.start.col },
				end: withHeader.end,
			};
	} else range = moveRange(state.range);
	if (!range) return undefined;
	const conditions = state.conditions.flatMap((condition) => {
		const ref = moveRange(condition.ref);
		return ref ? [{ ...condition, ref }] : [];
	});
	return conditions.length ? { ...state, range, conditions } : undefined;
}

/**
 * Moves the sort states a sheet holds: its own, its auto-filter's and its tables'. Call it before
 * the cells move: whether a header sits above a sheet's own sort is read from them.
 */
export function shiftSortStates(
	sheet: Worksheet,
	moveRange: MoveRange,
	moveTable: (table: Table) => MoveRange = () => moveRange,
): void {
	if (sheet.sortState) {
		const next = shiftSortState(sheet, sheet.sortState, moveRange);
		if (next) sheet.sortState = next;
		else delete sheet.sortState;
	}
	const filter = sheet.autoFilter;
	if (filter?.sortState) {
		// The filter's first row holds its header; its sort leaves it out.
		const next = shiftSortState(sheet, filter.sortState, moveRange, true);
		if (next) filter.sortState = next;
		else delete filter.sortState;
	}
	for (const table of sheet.tables) {
		if (!table.sortState) continue;
		const next = shiftSortState(sheet, table.sortState, moveTable(table), table.headerRow);
		if (next) table.sortState = next;
		else delete table.sortState;
	}
}
