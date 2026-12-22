import { describe, expect, it } from 'vitest';

import type { PptxChartData } from '../types';
import { movedSeriesOrder, reorderChartDataSeries } from './chart-series-order';

describe('movedSeriesOrder', () => {
	it('gives the earlier position of each series that moved', () => {
		expect(movedSeriesOrder([0, 1, 2], [0, 2, 1])).toEqual([0, 2, 1]);
		expect(movedSeriesOrder([5, 7, 9], [9, 5, 7])).toEqual([2, 0, 1]);
		expect(movedSeriesOrder([1, 1, 2], [2, 1, 1])).toEqual([2, 0, 1]);
	});

	it('gives nothing for an unchanged order or different series', () => {
		expect(movedSeriesOrder([0, 1], [0, 1])).toBeUndefined();
		expect(movedSeriesOrder([0, 1], [0, 2])).toBeUndefined();
		expect(movedSeriesOrder([0, 1], [0])).toBeUndefined();
	});
});

describe('reorderChartDataSeries', () => {
	it('moves the format records that name series by position with them', () => {
		const chart = {
			chartType: 'bar',
			categories: [],
			series: ['A', 'B', 'C'].map((name) => ({ name, values: [] })),
			style: { legendEntries: [{ index: 1, deleted: true }, { index: 5 }] },
			elementFormats: { chartArea: { a: 1 }, 'series:1': { b: 1 }, 'dataLabels:2': { c: 1 } },
		} as unknown as PptxChartData;
		reorderChartDataSeries(chart, [0, 2, 1]);
		expect(chart.series.map(({ name }) => name)).toEqual(['A', 'C', 'B']);
		expect(chart.style?.legendEntries).toEqual([{ index: 2, deleted: true }, { index: 5 }]);
		expect(chart.elementFormats).toEqual({
			chartArea: { a: 1 },
			'series:2': { b: 1 },
			'dataLabels:1': { c: 1 },
		});
	});
});
