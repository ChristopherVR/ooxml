import { createOfficeGuid } from '../crypto/uuid';
import { hasFilterCriteria } from './filter-menu';
import { compileAutoFilter, setRowFiltered, type FilterEvalOptions } from './filter-rows';
import type { AutoFilter, SheetViewFilter, Workbook, Worksheet } from './model';
import { setSheetFilters, UNSUPPORTED_VIEW } from './named-view-default';
import { viewRegionId } from './view-regions';
import { tableAutoFilter, tableFilterBounds } from './slicer/table-filter-range';

export {
	defaultViewWorkbook,
	leaveNamedView,
	reorderViewRows,
	restoreDefaultOrder,
	setSheetFilters,
	UNSUPPORTED_VIEW,
} from './named-view-default';

/** A view owns criteria. Sheet data, table definitions and manually hidden rows are shared. */
export function captureSheetFilters(
	sheet: Worksheet,
	previous: SheetViewFilter[] = [],
): SheetViewFilter[] {
	const result: SheetViewFilter[] = [];
	const capture = (filter: AutoFilter, tableId?: number) => {
		const old = previous.find((entry) => entry.tableId === tableId);
		const columns = structuredClone(filter.columns ?? []);
		if (
			columns.some((c) => (c.color && !c.color.style) || (!hasFilterCriteria(c) && !c.hiddenButton))
		)
			throw new Error(UNSUPPORTED_VIEW);
		result.push({
			id: filter.uid ?? old?.id ?? viewRegionId(sheet, tableId) ?? createOfficeGuid(),
			columns,
			...(old?.sort && { sort: structuredClone(old.sort) }),
			...(tableId !== undefined ? { tableId } : { range: structuredClone(filter.range) }),
		});
	};
	if (sheet.autoFilter) capture(sheet.autoFilter);
	for (const table of sheet.tables) {
		if (!table.headerRow) continue;
		if (table.filterNotModeled || table.columns.some((column) => column.hasOpaqueFilterCriteria))
			throw new Error(UNSUPPORTED_VIEW);
		const filter: AutoFilter = tableAutoFilter(table) ?? { range: tableFilterBounds(table) };
		if (table.filterUid) filter.uid = table.filterUid;
		capture(filter, table.id);
	}
	return result;
}

/** Conditional-format output for the colour and icon filters of a region. */
type FilterOptions = (filter: AutoFilter) => FilterEvalOptions;

/** Resolve each filter against its own region and combine overlapping row masks. */
export function applySheetFilters(
	book: Workbook,
	sheet: Worksheet,
	filters: SheetViewFilter[],
	options?: FilterOptions,
): void {
	applyViewRows(book, sheet, setSheetFilters(sheet, filters), options);
}

/** A column edit in one region must not reveal rows hidden by another. */
export function refreshViewRows(book: Workbook, sheet: Worksheet, options?: FilterOptions): void {
	const regions = sheet.autoFilter ? [sheet.autoFilter] : [];
	for (const table of sheet.tables) {
		if (table.headerRow)
			regions.push(tableAutoFilter(table) ?? { range: tableFilterBounds(table) });
	}
	applyViewRows(book, sheet, regions, options);
}

function applyViewRows(
	book: Workbook,
	sheet: Worksheet,
	regions: AutoFilter[],
	options?: FilterOptions,
): void {
	const visible = new Map<number, boolean>();
	let budget = 2_000_000;
	for (const filter of regions) {
		const { start, end } = filter.range;
		budget -= (end.row - start.row) * Math.max(1, filter.columns?.length ?? 0);
		if (budget < 0 || filter.columns?.some((c) => c.offset < 0 || c.offset > end.col - start.col))
			throw new Error(UNSUPPORTED_VIEW);
		const matches = compileAutoFilter(book, sheet, filter, options?.(filter));
		for (let row = start.row + 1; row <= end.row; row++)
			visible.set(row, visible.get(row) !== false && matches(row));
	}
	const filtered = regions.some((filter) => filter.columns?.some(hasFilterCriteria));
	for (const [row, shown] of visible) setRowFiltered(sheet, row, !shown, filtered);
}

/** Notes on each row what Default's filters do with it, before a view filters it its own way. */
export function stashDefaultRows(sheet: Worksheet): void {
	for (const [row, info] of [...sheet.rowInfo])
		if (info.filteredOut !== undefined)
			sheet.rowInfo.set(row, { ...info, defaultFilteredOut: info.filteredOut });
}
