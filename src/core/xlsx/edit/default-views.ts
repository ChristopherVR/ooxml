// A sheet view belongs to one user: a collaborator's change arrives for the worksheet as it is in
// Default, and only that state is ever sent. These run a step with every sheet back in Default and
// show the views again afterwards, in one synchronous turn, so nothing paints in between.
import {
	applySheetFilters,
	captureSheetFilters,
	leaveNamedView,
	reorderViewRows,
	setSheetFilters,
	stashDefaultRows,
	UNSUPPORTED_VIEW,
} from '../named-views';
import { setRowFiltered } from '../filter-rows';
import type { SheetViewOrder, Workbook, Worksheet } from '../model';
import type { EditContext } from './context';
import type { ExternalChange } from './external';
import { filterOptions } from './filter-options';
import { applyViewOrder, requirePlainCells, viewSortRegions } from './view-sort';

const inView = (workbook: Workbook) => workbook.sheets.filter((sheet) => sheet.activeNamedView);

/** Runs `read`, which must not change the workbook, on the Default state of every sheet. */
export function withDefaultViews<T>(workbook: Workbook, read: () => T): T {
	const saved = inView(workbook).map((sheet) => ({
		sheet,
		autoFilter: sheet.autoFilter,
		filters: sheet.tables.map((table) => table.columns.map((column) => column.filter)),
		rowInfo: sheet.rowInfo,
		rows: sheet.rows,
		active: sheet.activeNamedView,
	}));
	try {
		for (const { sheet } of saved) {
			sheet.rowInfo = new Map(sheet.rowInfo);
			if (sheet.activeNamedView?.orders) sheet.rows = new Map(sheet.rows);
			sheet.activeNamedView = { ...sheet.activeNamedView! };
			leaveNamedView(sheet);
		}
		return read();
	} finally {
		for (const { sheet, autoFilter, filters, rowInfo, rows, active } of saved) {
			if (autoFilter) sheet.autoFilter = autoFilter;
			else delete sheet.autoFilter;
			for (const [index, table] of sheet.tables.entries())
				for (const [offset, column] of table.columns.entries()) {
					const filter = filters[index]?.[offset];
					if (filter) column.filter = filter;
					else delete column.filter;
				}
			Object.assign(sheet, { rowInfo, rows, activeNamedView: active });
		}
	}
}

interface Personal {
	sheet: Worksheet;
	id: string;
	/** The view's criteria as they were shown. */
	shown: string;
	filteredRows: Map<number, boolean>;
	orders: SheetViewOrder[] | undefined;
}

function rowsAsShown(sheet: Worksheet, filteredRows: ReadonlyMap<number, boolean>): void {
	const flagged = [...sheet.rowInfo].flatMap(([row, info]) =>
		info.filteredOut === undefined ? [] : [row],
	);
	for (const row of new Set([...flagged, ...filteredRows.keys()]))
		setRowFiltered(sheet, row, filteredRows.get(row) === true, filteredRows.has(row));
}

/** Whether the view shows its rows in another order, or other rows, than it did. */
function rowsMoved({ sheet, filteredRows, orders }: Personal): boolean {
	const next = sheet.activeNamedView?.orders ?? [];
	const known = orders ?? [];
	if (
		next.length !== known.length ||
		next.some(({ range, sourceRows }, i) => {
			const old = known[i]!;
			return (
				range.start.row !== old.range.start.row ||
				range.start.col !== old.range.start.col ||
				range.end.col !== old.range.end.col ||
				sourceRows.length !== old.sourceRows.length ||
				sourceRows.some((row, at) => row !== old.sourceRows[at])
			);
		})
	)
		return true;
	let left = filteredRows.size;
	for (const [row, info] of sheet.rowInfo) {
		if (info.filteredOut === undefined) continue;
		left--;
		if (filteredRows.get(row) !== info.filteredOut) return true;
	}
	return left !== 0;
}

/**
 * Shows a view again: `kept` as it was, `moved` with other rows or another order, `gone` when the
 * change made it unusable and Default stays. It is evaluated again only when `reapply` is set (rows
 * can have moved) or its own criteria changed.
 */
function resume(ctx: EditContext, before: Personal, reapply: boolean): 'kept' | 'moved' | 'gone' {
	const { sheet } = before;
	const filters = sheet.namedSheetViews?.find((view) => view.id === before.id)?.filters;
	if (!filters) return 'gone';
	try {
		const defaults = captureSheetFilters(sheet);
		if (!reapply && JSON.stringify(filters) === before.shown) {
			// As in Default, a changed value does not filter or sort the view again.
			for (const { range } of before.orders ?? []) requirePlainCells(sheet, range);
			stashDefaultRows(sheet);
			sheet.activeNamedView = { id: before.id, defaults };
			for (const order of before.orders ?? []) reorderViewRows(sheet, order, false);
			if (before.orders) sheet.activeNamedView.orders = before.orders;
			setSheetFilters(sheet, filters);
			rowsAsShown(sheet, before.filteredRows);
			return 'kept';
		}
		const index = ctx.workbook.sheets.indexOf(sheet);
		const regions = viewSortRegions(sheet, filters);
		if (regions.some(({ range }) => ctx.arrays?.intersect(index, range).length))
			throw new Error(UNSUPPORTED_VIEW);
		stashDefaultRows(sheet);
		sheet.activeNamedView = { id: before.id, defaults };
		applyViewOrder(sheet, regions);
		applySheetFilters(ctx.workbook, sheet, filters, (filter) => filterOptions(ctx, sheet, filter));
		return rowsMoved(before) ? 'moved' : 'kept';
	} catch {
		leaveNamedView(sheet);
		return 'gone';
	}
}

/**
 * Applies an external change to the Default state of every sheet, then shows the views again. A
 * change that failed part way reports nothing, so `moved` tells when it left other rows on screen.
 */
export function changeDefaultViews(
	ctx: EditContext,
	apply: () => ExternalChange | undefined,
	moved?: () => void,
): ExternalChange | undefined {
	const personal = inView(ctx.workbook).map((sheet): Personal => {
		const { id, orders } = sheet.activeNamedView!;
		const filters = sheet.namedSheetViews?.find((view) => view.id === id)?.filters;
		const filteredRows = new Map<number, boolean>();
		for (const [row, info] of sheet.rowInfo)
			if (info.filteredOut !== undefined) filteredRows.set(row, info.filteredOut);
		leaveNamedView(sheet);
		return { sheet, id, shown: JSON.stringify(filters), filteredRows, orders };
	});
	let change: ExternalChange | undefined;
	let failed = true;
	try {
		change = apply();
		failed = false;
	} finally {
		// Without a change the sheets are as they were, and so are the views.
		const reapply = failed || !!change?.structural;
		const touched = change?.sheets && new Set(change.sheets);
		let other = false;
		for (const before of personal) {
			const index = ctx.workbook.sheets.indexOf(before.sheet);
			if (index < 0) continue;
			const shown = resume(ctx, before, reapply);
			// A sorted view shows the changed cells in other rows than the change names.
			const sorted =
				!!change && !!before.sheet.activeNamedView?.orders && (touched?.has(index) ?? true);
			if (shown !== 'kept' || sorted) other = true;
		}
		if (other && failed) moved?.();
		else if (other) {
			change ??= { label: 'Remote change' };
			change.structural = true;
			delete change.ranges;
		}
	}
	return change;
}
