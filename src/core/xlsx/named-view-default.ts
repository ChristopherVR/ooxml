// Putting a sheet back in Default. Saving and sharing need only this, so it is apart from
// named-views.ts, which evaluates filters.
import { formatRange } from './address';
import { setRowFiltered } from './filter-row-state';
import type { AutoFilter, SheetViewFilter, SheetViewOrder, Workbook, Worksheet } from './model';
import { setViewCriteria, tableAutoFilter, tableFilterBounds } from './slicer/table-filter-range';

export const UNSUPPORTED_VIEW = 'This sheet view has filters or sorts that cannot be applied here.';

/** Puts the criteria on the sheet and its tables without filtering a row; returns the regions. */
export function setSheetFilters(sheet: Worksheet, filters: SheetViewFilter[]): AutoFilter[] {
	const entries = new Map(filters.map((entry) => [entry.tableId, entry]));
	if (entries.size !== filters.length) throw new Error(UNSUPPORTED_VIEW);
	const regions: AutoFilter[] = [];
	const current = sheet.autoFilter;
	if (current) {
		const entry = entries.get(undefined);
		if (entry && (!entry.range || formatRange(entry.range) !== formatRange(current.range)))
			throw new Error(UNSUPPORTED_VIEW);
		const next = { ...current };
		if (entry?.columns.length) next.columns = structuredClone(entry.columns);
		else delete next.columns;
		sheet.autoFilter = next;
		regions.push(next);
		entries.delete(undefined);
	}
	for (const table of sheet.tables) {
		if (!table.headerRow) continue;
		const entry = entries.get(table.id);
		entries.delete(table.id);
		for (const column of table.columns) setViewCriteria(column, undefined);
		for (const column of entry?.columns ?? []) {
			const target = table.columns[column.offset];
			if (!target) throw new Error(UNSUPPORTED_VIEW);
			const { offset: _offset, hiddenButton: _button, sourceXml: _xml, ...criteria } = column;
			setViewCriteria(target, criteria);
		}
		regions.push(tableAutoFilter(table) ?? { range: tableFilterBounds(table) });
	}
	if (entries.size) throw new Error(UNSUPPORTED_VIEW);
	return regions;
}

/** Apply a permutation from an immutable snapshot of the affected rows. On export
 * only the affected row maps are detached. Cells on either side stay in place. */
export function reorderViewRows(sheet: Worksheet, order: SheetViewOrder, inverse: boolean): void {
	const {
		range: { start, end },
		sourceRows,
	} = order;
	const count = end.row - start.row + 1;
	if (
		sourceRows.length !== count ||
		new Set(sourceRows).size !== count ||
		sourceRows.some((row) => !Number.isInteger(row) || row < start.row || row > end.row)
	)
		throw new Error(UNSUPPORTED_VIEW);
	const rows = sourceRows.map((_, i) => sheet.rows.get(start.row + i));
	for (const [i, row] of sourceRows.entries()) {
		const here = start.row + i;
		if (row === here) continue;
		const from = inverse ? here : row;
		const to = inverse ? row : here;
		const copy = new Map(rows[to - start.row]);
		for (const col of copy.keys()) if (col >= start.col && col <= end.col) copy.delete(col);
		for (const [col, cell] of rows[from - start.row] ?? [])
			if (col >= start.col && col <= end.col) copy.set(col, cell);
		if (copy.size) sheet.rows.set(to, copy);
		else sheet.rows.delete(to);
	}
}

export function restoreDefaultOrder(sheet: Worksheet): void {
	const active = sheet.activeNamedView;
	if (!active?.orders) return;
	for (const order of active.orders) reorderViewRows(sheet, order, true);
	delete active.orders;
}

/**
 * Puts a sheet back in Default: its row order, its criteria and the rows those had hidden. They
 * are not evaluated again, since a filter does not follow a changed value until it is reapplied.
 */
export function leaveNamedView(sheet: Worksheet): void {
	const active = sheet.activeNamedView;
	if (!active) return;
	restoreDefaultOrder(sheet);
	setSheetFilters(sheet, active.defaults);
	for (const [row, { defaultFilteredOut, ...info }] of [...sheet.rowInfo]) {
		if (defaultFilteredOut === undefined && info.filteredOut === undefined) continue;
		sheet.rowInfo.set(row, info);
		setRowFiltered(sheet, row, defaultFilteredOut === true, defaultFilteredOut !== undefined);
	}
	delete sheet.activeNamedView;
}

/** A save can overlap an edit. Never switch the live grid back to Default while serializing. */
export function defaultViewWorkbook(book: Workbook): Workbook {
	if (!book.sheets.some((sheet) => sheet.activeNamedView)) return book;
	const result = { ...book, sheets: book.sheets.slice() };
	book.sheets.forEach((sheet, index) => {
		if (!sheet.activeNamedView) return;
		// Formulas such as SUBTOTAL can have a different cached result in Default.
		result.valuesStale = true;
		const copy = {
			...sheet,
			rowInfo: new Map(sheet.rowInfo),
			tables: structuredClone(sheet.tables),
			rows: sheet.activeNamedView.orders ? new Map(sheet.rows) : sheet.rows,
			activeNamedView: { ...sheet.activeNamedView },
		};
		result.sheets[index] = copy;
		leaveNamedView(copy);
	});
	return result;
}
