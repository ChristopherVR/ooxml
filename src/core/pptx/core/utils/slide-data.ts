import type { PptxChartData } from '../types/chart';
import type { TablePptxElement } from '../types/elements';

/** Only the plotted series cache. Never open linked or embedded workbooks for an inspection. */
export function chartSnapshot(chart: PptxChartData) {
	let truncated = chart.categories.length > 24 || chart.series.length > 6;
	function label(value: string) {
		if (value.length > 160) truncated = true;
		return value.slice(0, 160);
	}
	const categories = chart.categories.slice(0, 24).map(label);
	const series = chart.series.slice(0, 6).map(({ name, values, blanks, xValues, numberFormat }) => {
		if (values.length > 24 || (xValues?.length ?? 0) > 24) truncated = true;
		return {
			name: label(name),
			...(numberFormat && numberFormat !== 'General' && { numberFormat: label(numberFormat) }),
			values: values.slice(0, 24).map((n, i) => (blanks?.[i] ? null : n)),
			...(xValues && { xValues: xValues.slice(0, 24) }),
		};
	});
	return { categories, series, truncated };
}

export function tableSnapshot(data: NonNullable<TablePptxElement['tableData']>) {
	let truncated = data.rows.length > 20;
	const rows = data.rows.slice(0, 20).map(({ cells }) => {
		if (cells.length > 12) truncated = true;
		return cells.slice(0, 12).map(({ text = '' }) => {
			if (text.length > 300) truncated = true;
			return text.slice(0, 300);
		});
	});
	return { rows, truncated };
}
