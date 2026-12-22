// What a saved sheet view still applies to. A collaborator can remove or move a table or the
// AutoFilter while a view of it is on its way, so a view is matched to the sheet again.
import { formatRange, type CellRange } from './address';
import type { SheetViewFilter, Workbook, Worksheet } from './model';
import { tableFilterBounds } from './slicer/table-filter';

type Offset = { offset: number };

const widthOf = ({ start, end }: CellRange): number => end.col - start.col;

function within<T extends Offset>(items: T[], width: number, by: number): T[] {
	if (!by && items.every(({ offset }) => offset <= width)) return items;
	return items.flatMap((item) => {
		const offset = item.offset + by;
		return offset < 0 || offset > width ? [] : [{ ...item, offset }];
	});
}

/** `filter` on the area it names now, or undefined when that is gone. */
function rebind(sheet: Worksheet, filter: SheetViewFilter): SheetViewFilter | undefined {
	const { tableId, range } = filter;
	const next: SheetViewFilter = { ...filter };
	let area: CellRange;
	let by = 0;
	if (tableId !== undefined) {
		// A revision id survives the renumbering of tables two peers added at once.
		const table =
			sheet.tables.find((entry) => entry.filterUid === filter.id) ??
			sheet.tables.find((entry) => entry.id === tableId);
		if (!table) return undefined;
		next.tableId = table.id;
		area = tableFilterBounds(table);
	} else {
		if (!sheet.autoFilter || !range) return undefined;
		area = sheet.autoFilter.range;
		if (formatRange(area) !== formatRange(range)) next.range = structuredClone(area);
		// Same width: the columns moved with the filter. Otherwise keep each column's address.
		if (widthOf(area) !== widthOf(range)) by = range.start.col - area.start.col;
	}
	const width = widthOf(area);
	next.columns = within(filter.columns, width, by);
	if (filter.sort) {
		const levels = within(filter.sort.levels, width, by);
		if (!levels.length || area.start.row >= area.end.row) delete next.sort;
		else if (levels !== filter.sort.levels) next.sort = { ...filter.sort, levels };
	}
	const same =
		next.tableId === tableId &&
		next.range === range &&
		next.columns === filter.columns &&
		next.sort === filter.sort;
	return same ? filter : next;
}

/** The filters of a view that still have a table or AutoFilter; the same list when all do. */
export function liveViewFilters(sheet: Worksheet, filters: SheetViewFilter[]): SheetViewFilter[] {
	const owners = new Set<number | undefined>();
	const live = filters.flatMap((filter) => {
		const next = rebind(sheet, filter);
		if (!next || owners.has(next.tableId)) return [];
		owners.add(next.tableId);
		return [next];
	});
	return live.length === filters.length && live.every((filter, i) => filter === filters[i])
		? filters
		: live;
}

/**
 * The revision id a view's filter names a table or the AutoFilter (no `tableId`) by. One the file
 * did not have is kept with the views only: written on the table while a collaborator removes it,
 * it would bring the table back.
 */
export function viewRegionId(sheet: Worksheet, tableId?: number): string | undefined {
	const declared =
		tableId === undefined
			? sheet.autoFilter?.uid
			: sheet.tables.find((table) => table.id === tableId)?.filterUid;
	if (declared) return declared;
	for (const view of sheet.namedSheetViews ?? []) {
		const filter = view.filters?.find((entry) => entry.tableId === tableId);
		if (filter) return filter.id;
	}
	return undefined;
}

/** The workbook to save, with the ids its changed views name tables and AutoFilters by. */
export function identifyViewRegions(book: Workbook): Workbook {
	const lacks = (sheet: Worksheet): boolean =>
		!!sheet.namedViewsChanged &&
		((!!sheet.autoFilter && !sheet.autoFilter.uid && !!viewRegionId(sheet)) ||
			sheet.tables.some((table) => !table.filterUid && !!viewRegionId(sheet, table.id)));
	if (!book.sheets.some(lacks)) return book;
	const sheets = book.sheets.map((sheet) => {
		if (!lacks(sheet)) return sheet;
		const copy = { ...sheet };
		const uid = viewRegionId(sheet);
		if (copy.autoFilter && uid) copy.autoFilter = { ...copy.autoFilter, uid };
		copy.tables = sheet.tables.map((table) => {
			const filterUid = viewRegionId(sheet, table.id);
			return filterUid ? { ...table, filterUid } : table;
		});
		return copy;
	});
	return { ...book, sheets };
}
