// Only a save writes these ids, so they are apart from what every reader of views loads.
import type { Workbook, Worksheet } from '../model';
import { viewRegionId } from '../view-regions';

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
