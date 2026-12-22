import { compileAutoFilter, filterUnjudged } from './filter-criteria';
import { setRowFiltered } from './filter-row-state';
import type { Workbook, Worksheet } from './model';

export { compileAutoFilter, filterUnjudged, rowMatchesFilter } from './filter-criteria';
export { setRowFiltered } from './filter-row-state';
export type { FilterEvalOptions } from './filter-criteria';

/** Removes Excel's hidden AutoFilter name on the affected sheet only. */
export function removeFilterDatabaseName(workbook: Workbook, sheetIndex: number): void {
	workbook.definedNames = workbook.definedNames.filter(
		(name) => name.localSheet !== sheetIndex || name.name.toLowerCase() !== '_xlnm._filterdatabase',
	);
}

/** Removing the filter restores rows hidden only by it, retaining manual hiding. */
export function clearFilteredRows(sheet: Worksheet, includesRow = (_row: number) => true): void {
	for (const [row, info] of sheet.rowInfo)
		if ((info.filteredOut !== undefined || info.manuallyHidden !== undefined) && includesRow(row))
			setRowFiltered(sheet, row, false);
}

/**
 * Loaded rows have a combined hidden bit; infer the filter cause from supported criteria.
 * A row's `filteredOut` label is read first: a table filters through its own auto-filter (and a
 * table slicer through the table), so a sheet whose only filters are table filters has no
 * `sheet.autoFilter`. An unlabelled row still needs the sheet auto-filter to infer its state.
 */
export function isFilteredRow(
	workbook: Workbook,
	sheet: Worksheet,
	row: number,
	matches?: (row: number) => boolean,
): boolean {
	const info = sheet.rowInfo.get(row);
	if (info?.filteredOut !== undefined) return info.filteredOut;
	const filter = sheet.autoFilter;
	if (!filter) return false;
	return (
		!!info?.hidden &&
		row > filter.range.start.row &&
		row <= filter.range.end.row &&
		(filterUnjudged(filter) || !(matches ?? compileAutoFilter(workbook, sheet, filter))(row))
	);
}

/** Capture loaded filter state so editing a value does not implicitly reapply the filter. */
export function readFilteredRows(workbook: Workbook): void {
	for (const sheet of workbook.sheets) {
		const filter = sheet.autoFilter;
		if (!filter) continue;
		const matches = compileAutoFilter(workbook, sheet, filter);
		for (const [row, info] of sheet.rowInfo)
			if (row > filter.range.start.row && row <= filter.range.end.row && info.hidden)
				info.filteredOut = isFilteredRow(workbook, sheet, row, matches);
	}
}
