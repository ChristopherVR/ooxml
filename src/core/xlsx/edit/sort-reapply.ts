// Data > Reapply for sorting: re-runs the sort saved with a table, auto-filter or sheet.
import { type CellAddress, rangeContains } from '../address';
import type { SortState, Workbook, Worksheet } from '../model';
import { type EditContext, sheetAt } from './context';
import { sortRows } from './sort';
import { keyOfLevel, resolveSortOptions } from './sort-conditions';
import type { SortKey } from './sort-keys';

/** The saved sort that applies at `at`: its table's, then the filter's, then the sheet's. */
export function savedSortAt(sheet: Worksheet, at?: CellAddress): SortState | undefined {
	const table = at && sheet.tables.find((t) => rangeContains(t.range, at));
	if (table) return table.sortState;
	return sheet.autoFilter?.sortState ?? sheet.sortState;
}

/** The sort levels a saved `sortState` stands for. */
export function keysOfSortState(workbook: Workbook, state: SortState): SortKey[] {
	return state.conditions.map((c) =>
		keyOfLevel(workbook, c, state.columnSort ? c.ref.start.row : c.ref.start.col),
	);
}

/** Applies `state` to its own data range (the header is not part of it). */
export function reapplySavedSort(ctx: EditContext, s: number, state: SortState): void {
	const sheet = sheetAt(ctx.workbook, s);
	const keys = keysOfSortState(ctx.workbook, state);
	if (!keys.length) return;
	const options = resolveSortOptions(ctx, s, keys, {
		...(state.columnSort ? { leftToRight: true } : {}),
		...(state.caseSensitive ? { caseSensitive: true } : {}),
	});
	sortRows(sheet, state.range, keys, false, options);
}
