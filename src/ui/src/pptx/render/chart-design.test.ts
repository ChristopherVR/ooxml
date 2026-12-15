import type { PptxChartData } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';
import { changeDesignChartType, designChartType, DESIGN_CHART_TYPES } from './chart-design';

const data: PptxChartData = {
	chartType: 'bar',
	title: 'Bookings',
	categories: ['Mon', 'Tue'],
	series: [
		{ name: 'Cafe', values: [1, 2], idx: 3 },
		{ name: 'Park', values: [4, 5], idx: 5 },
	],
	style: { hasTitle: true },
};

it('distinguishes columns from horizontal bars and preserves the chart when reselected', () => {
	expect(designChartType(data)).toBe('column');
	expect(new Set(DESIGN_CHART_TYPES.map((item) => item.id)).size).toBe(DESIGN_CHART_TYPES.length);
	expect(changeDesignChartType(data, { type: 'column', grouping: 'clustered' })).toBe(data);
	expect(changeDesignChartType(data, { type: 'unknown', grouping: 'stacked' })).toBe(data);
	const bars = changeDesignChartType(data, { type: 'bar', grouping: 'stacked' });
	expect(bars).toMatchObject({ ...data, barDirection: 'bar', grouping: 'stacked' });
	expect(designChartType(bars)).toBe('bar');
	expect(changeDesignChartType(bars, { type: 'column', grouping: 'percentStacked' })).toMatchObject(
		{ ...data, barDirection: 'col', grouping: 'percentStacked' },
	);
	expect(data).not.toHaveProperty('barDirection');
});

it('requires three or four price series for stock, and assigns plots for a combination', () => {
	expect(changeDesignChartType(data, { type: 'stock', grouping: 'clustered' })).toBe(data);
	const combo = changeDesignChartType(data, { type: 'combo', grouping: 'clustered' });
	expect(combo.series.map((item) => item.seriesChartType)).toEqual(['bar', 'line']);
	const hidden = { ...data, filteredSeries: [{ idx: 2, order: 2, name: 'Library' }] };
	expect(changeDesignChartType(hidden, { type: 'histogram', grouping: 'clustered' })).toBe(hidden);
});

it('drops plot overrides when leaving a combo, preserves the series and uses core data conversion', () => {
	const combo: PptxChartData = {
		...data,
		chartType: 'combo',
		series: data.series.map((item) => ({ ...item, seriesChartType: 'line' })),
	};
	const result = changeDesignChartType(combo, { type: 'scatter', grouping: 'stacked' });
	expect(result.chartType).toBe('scatter');
	expect(result.categories).toEqual(['1', '2']);
	expect(result.series).toEqual(data.series);
	expect(result.grouping).toBeUndefined();
	expect(combo.series[0]?.seriesChartType).toBe('line');
});

it('removes the cumulative line when changing Pareto back to Histogram', () => {
	const pareto = changeDesignChartType(data, { type: 'pareto', grouping: 'clustered' });
	expect(designChartType(pareto)).toBe('pareto');
	const histogram = changeDesignChartType(pareto, { type: 'histogram', grouping: 'clustered' });
	expect(designChartType(histogram)).toBe('histogram');
	expect(histogram.series).toEqual(data.series);
	expect(designChartType(pareto)).toBe('pareto');
});
