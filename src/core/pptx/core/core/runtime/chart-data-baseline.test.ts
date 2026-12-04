import { describe, expect, it } from 'vitest';

import type { PptxChartData } from '../../types';
import {
	chartDataBaseline,
	chartDataFromBaseline,
	editChartDataBaseline,
	matchesChartDataBaseline,
} from './chart-data-baseline';

function chart(workbook = new Uint8Array([80, 75, 3, 4, 1, 2, 3])): PptxChartData {
	return {
		chartType: 'bar',
		categories: ['Q1', 'Q2'],
		series: [{ name: 'Sales', values: [1, 2], color: '#4472C4' }],
		chartPartPath: 'ppt/charts/chart1.xml',
		externalData: {
			relId: 'rId1',
			targetPath: '../embeddings/book.xlsx',
			embeddedWorkbookData: workbook,
		},
	} as PptxChartData;
}

describe('chart data baseline', () => {
	it('matches the data it recorded and keeps the workbook out of the JSON', () => {
		const data = chart();
		const baseline = chartDataBaseline(data);
		expect(matchesChartDataBaseline(baseline, data)).toBe(true);
		expect(matchesChartDataBaseline(baseline, chart())).toBe(true);
		expect(baseline.json.length).toBeLessThan(JSON.stringify(data).length);
		expect(baseline.json).not.toContain('"0":80');
		expect(matchesChartDataBaseline(undefined, data)).toBe(false);
	});

	it('sees every edit of the data, nested or not', () => {
		const baseline = chartDataBaseline(chart());
		const value = chart();
		value.series[0]!.values[1] = 3;
		expect(matchesChartDataBaseline(baseline, value)).toBe(false);
		const name = chart();
		name.series[0]!.name = 'Revenue';
		expect(matchesChartDataBaseline(baseline, name)).toBe(false);
		const added = chart();
		added.title = 'Title';
		expect(matchesChartDataBaseline(baseline, added)).toBe(false);
	});

	it('sees a workbook edited in place, replaced, resized, added or removed', () => {
		const data = chart();
		const baseline = chartDataBaseline(data);
		data.externalData!.embeddedWorkbookData![4] = 9;
		expect(matchesChartDataBaseline(baseline, data)).toBe(false);
		data.externalData!.embeddedWorkbookData![4] = 1;
		expect(matchesChartDataBaseline(baseline, data)).toBe(true);
		expect(matchesChartDataBaseline(baseline, chart(new Uint8Array([80, 75, 3, 4, 1, 2, 4])))).toBe(
			false,
		);
		expect(matchesChartDataBaseline(baseline, chart(new Uint8Array([80, 75, 3, 4, 1, 2])))).toBe(
			false,
		);
		const without = chart();
		delete without.externalData!.embeddedWorkbookData;
		expect(matchesChartDataBaseline(baseline, without)).toBe(false);
		const extra = { ...chart(), extra: new Uint8Array([1]) } as unknown as PptxChartData;
		expect(matchesChartDataBaseline(baseline, extra)).toBe(false);
	});

	it('keeps its own copy of the workbook bytes', () => {
		const data = chart();
		const baseline = chartDataBaseline(data);
		data.externalData!.embeddedWorkbookData!.fill(0);
		const restored = chartDataFromBaseline(baseline);
		expect(restored.externalData?.embeddedWorkbookData).toEqual(
			new Uint8Array([80, 75, 3, 4, 1, 2, 3]),
		);
		restored.externalData!.embeddedWorkbookData![0] = 0;
		expect(chartDataFromBaseline(baseline).externalData?.embeddedWorkbookData?.[0]).toBe(80);
	});

	it('restores the recorded data and edits it into a new baseline', () => {
		const baseline = chartDataBaseline(chart());
		const restored = chartDataFromBaseline(baseline);
		expect(restored.series).toEqual(chart().series);
		expect(restored.externalData?.embeddedWorkbookData).toBeInstanceOf(Uint8Array);
		const moved = editChartDataBaseline(baseline, (data) => {
			data.chartPartPath = 'ppt/charts/chart2.xml';
		});
		expect(chartDataFromBaseline(moved).chartPartPath).toBe('ppt/charts/chart2.xml');
		expect(chartDataFromBaseline(baseline).chartPartPath).toBe('ppt/charts/chart1.xml');
		const copy = { ...chart(), chartPartPath: 'ppt/charts/chart2.xml' } as PptxChartData;
		expect(matchesChartDataBaseline(moved, copy)).toBe(true);
	});
});
