// Only the Default state of a worksheet is ever sent: a sheet view belongs to one user. Apart from
// edit/default-views.ts, which applies a remote change under a view and needs the sort and filter code.
import { leaveNamedView } from '../named-view-default';
import type { Workbook } from '../model';

/** Runs `read`, which must not change the workbook, on the Default state of every sheet. */
export function withDefaultViews<T>(workbook: Workbook, read: () => T): T {
	const saved = workbook.sheets
		.filter((sheet) => sheet.activeNamedView)
		.map((sheet) => ({
			sheet,
			autoFilter: sheet.autoFilter,
			filters: sheet.tables.map((table) =>
				table.columns.map(({ filter, viewCriteria }) => ({ filter, viewCriteria })),
			),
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
					const { filter, viewCriteria } = filters[index]?.[offset] ?? {};
					if (filter) column.filter = filter;
					else delete column.filter;
					if (viewCriteria) column.viewCriteria = viewCriteria;
					else delete column.viewCriteria;
				}
			Object.assign(sheet, { rowInfo, rows, activeNamedView: active });
		}
	}
}
