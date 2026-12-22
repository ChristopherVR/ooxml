// A table's filter as a region with criteria, apart from the code that evaluates it.
import type { AutoFilter, Table } from '../model';

/** The table's data rows' range (header and totals rows excluded from filtering). */
export function tableFilterBounds(table: Table) {
	return {
		start: table.range.start,
		end: { ...table.range.end, row: table.range.end.row - (table.totalsRow ? 1 : 0) },
	};
}

/** The table's value-list filters in the auto-filter shape the row matcher understands. */
export function tableAutoFilter(table: Table): AutoFilter | undefined {
	const columns = table.columns.flatMap((column, offset) =>
		column.filter
			? [
					{
						offset,
						values: [...column.filter.values],
						...(column.filter.blank ? { blank: true } : {}),
					},
				]
			: [],
	);
	if (!columns.length) return undefined;
	return { range: tableFilterBounds(table), columns };
}
