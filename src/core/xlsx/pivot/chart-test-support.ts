import { loadXlsx } from '../read';
import { saveXlsx } from '../write';
import { chartSpaceFromObject } from '../write/chart-space';
import { chartObjectFromSpace } from '../read/chart';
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

// Excel 16 writes the column group first even when the line is series zero.
export async function combo(kind: 'line' | 'area' = 'line') {
	const { book, name } = setup();
	const chart = chartOf(book);
	const [chairs, pens] = chart.series;
	const { plotArea } = chartSpaceFromObject({
		...chart,
		series: [pens!],
		extraGroups: [
			{
				chartType: kind,
				secondary: true,
				series: [{ ...chairs!, nameRef: "'Pivot Report'!$C$5:$C$6" }],
			},
		],
	});
	const [column, overlay] = plotArea.groups;
	const bar = column!.series[0]!;
	const line = overlay!.series[0]!;
	bar.index = bar.order = 1;
	line.index = line.order = 0;
	line.values!.cache!.formatCode = '0.00';
	book.sheets[2]!.drawings[0] = chartObjectFromSpace({ ...chart.chartSpace!, plotArea }, chart);
	const loaded = await loadXlsx(await saveXlsx(book));
	return { book: loaded, edit: createEditSession(loaded), name };
}
