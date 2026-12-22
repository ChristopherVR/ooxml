// A table's filter as a region with criteria, apart from the code that evaluates it.
import type { AutoFilter, FilterCriteria, Table, TableColumn } from '../model';

/** The table's data rows' range (header and totals rows excluded from filtering). */
export function tableFilterBounds(table: Table) {
	return {
		start: table.range.start,
		end: { ...table.range.end, row: table.range.end.row - (table.totalsRow ? 1 : 0) },
	};
}

/** Puts a sheet view's criteria on a table column: a value list as the table holds it, or others. */
export function setViewCriteria(column: TableColumn, criteria: FilterCriteria | undefined): void {
	delete column.filter;
	delete column.viewCriteria;
	if (!criteria) return;
	const { values, blank, dateGroups } = criteria;
	if ((values || blank) && !dateGroups?.length)
		column.filter = { values: [...(values ?? [])], ...(blank ? { blank: true } : {}) };
	else column.viewCriteria = structuredClone(criteria);
}

/** The table's filters in the auto-filter shape the row matcher understands. */
export function tableAutoFilter(table: Table): AutoFilter | undefined {
	const columns = table.columns.flatMap((column, offset) => {
		if (column.viewCriteria) return [{ offset, ...column.viewCriteria }];
		return column.filter
			? [
					{
						offset,
						values: [...column.filter.values],
						...(column.filter.blank ? { blank: true } : {}),
					},
				]
			: [];
	});
	if (!columns.length) return undefined;
	return { range: tableFilterBounds(table), columns };
}
