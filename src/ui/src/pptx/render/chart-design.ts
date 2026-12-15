import type { PptxChartData } from 'ooxml-core/pptx';

import { CHART_TYPE_OPTIONS, patchChartData } from './chart-editor-options';
import { resolveDisplayedChartType } from './chart-pareto-data';
import { INSERT_CHART_GROUPINGS, INSERT_CHART_TYPES } from './insert-chart';

/** The type picker distinguishes vertical columns and horizontal bars, as Insert does. */
export const DESIGN_CHART_TYPES = [
	...INSERT_CHART_TYPES.filter((entry) => entry.id === 'column'),
	...CHART_TYPE_OPTIONS.map(({ value, label, labelKey }) => ({ id: value, label, labelKey })),
];

export function designChartType(data: PptxChartData): string {
	if (data.chartType === 'bar' && data.barDirection !== 'bar') return 'column';
	return resolveDisplayedChartType(data);
}

const extendedTypes = new Set([
	'funnel',
	'waterfall',
	'treemap',
	'sunburst',
	'boxWhisker',
	'histogram',
	'regionMap',
	'pareto',
]);

/** Only classic charts have c15 filtered series. Converting to ChartEx would discard them. */
export function canFilterChartData(data: PptxChartData): boolean {
	return !extendedTypes.has(data.chartType) && data.chartType !== 'stock';
}

export function designChartChoices(data: PptxChartData) {
	return DESIGN_CHART_TYPES.filter(({ id }) => {
		if ((extendedTypes.has(id) || id === 'stock') && data.filteredSeries?.length) return false;
		if (id === 'stock') return data.series.length === 3 || data.series.length === 4;
		if (id === 'combo') return data.series.length >= 2;
		return true;
	});
}

/** Keep the existing chart, its data, and any format the selected family can still use. */
export function changeDesignChartType(
	data: PptxChartData,
	choice: { type: string; grouping: string },
): PptxChartData {
	const type = designChartChoices(data).find((item) => item.id === choice.type)?.id;
	if (!type) return data;
	const chartType = type === 'column' ? 'bar' : type;
	const grouped = chartType === 'bar' || chartType === 'line' || chartType === 'area';
	const grouping = grouped
		? INSERT_CHART_GROUPINGS.find((item) => item.id === choice.grouping)?.id
		: undefined;
	const sameType = type === designChartType(data);
	if (sameType && (!grouping || grouping === (data.grouping ?? 'clustered'))) return data;
	const next = patchChartData(data, {
		chartType,
		...(chartType === 'bar' && { barDirection: type === 'column' ? 'col' : 'bar' }),
		...(grouping && { grouping, ...(data.groupingStandard && { groupingStandard: false }) }),
	});
	// The default combination plots the last series as a line over clustered columns.
	if (chartType === 'combo') {
		next.series = next.series.map((series, i) => ({
			...series,
			seriesChartType: i === next.series.length - 1 ? 'line' : 'bar',
		}));
		next.barDirection = 'col';
	}
	// A plot-specific type would keep the old combination after a whole-chart switch.
	if (data.chartType === 'combo' && chartType !== 'combo') {
		next.series = next.series.map(({ seriesChartType: _type, ...series }) => series);
	}
	if (designChartType(data) === 'pareto' && chartType === 'histogram') {
		// Both use the histogram chart type. The cumulative line distinguishes Pareto.
		const bars = next.series.filter((series) => series.histogramOptions?.layout !== 'pareto');
		if (!bars.length) return data;
		next.series = bars;
	}
	return next;
}
