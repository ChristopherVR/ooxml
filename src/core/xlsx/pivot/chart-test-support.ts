import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { PivotLayout, Workbook } from '../model';
import { createWorkbook } from '../workbook';

export const anchor = {
	from: { row: 0, col: 5, rowOffset: 0, colOffset: 0 },
	ext: { cx: 4_000_000, cy: 2_000_000 },
};

export function chartOf(book: Workbook, index = 0) {
	const chart = book.sheets[2]?.drawings[index];
	if (chart?.kind !== 'chart') throw new Error('Missing chart');
	return chart;
}

export function setup(table = false, layout: PivotLayout = 'tabular') {
	const book = createWorkbook({ sheets: ['Sales Data', 'Pivot Report', 'Charts'] });
	const edit = createEditSession(book);
	const rows = [
		['Region', 'Product', 'Amount', 'Year'],
		['North', 'Pens', 20, 2025],
		['South', 'Chairs', 15, 2026],
		['North', 'Chairs', 4, 2025],
	];
	rows.forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, String(value))));
	const source = table
		? edit.createTable(0, parseRange('A1:D4')!, true).name
		: "'Sales Data'!A1:D4";
	const name = edit.createPivotTable(
		1,
		{ row: 2, col: 1 },
		{
			source,
			rowField: 'Region',
			columnField: 'Product',
			valueField: 'Amount',
			layout,
			pageFilter: { field: 'Year' },
		},
	);
	edit.addPivotChart(2, 1, name, anchor);
	return { book, edit, name, source };
}
