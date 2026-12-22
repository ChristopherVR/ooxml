import type { PptxChartData } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import {
	currentChartFormatTarget,
	currentChartPart,
	pickChartFormatTarget,
	pickChartPart,
} from './chart-series-selection';

const chart = (...ids: (number | undefined)[]) => ({
	id: 'c1',
	chartData: {
		chartType: 'bar',
		categories: ['Q1'],
		series: ids.map((idx, at) => ({
			name: `S${at}`,
			values: [1],
			...(idx === undefined ? {} : { idx }),
		})),
	} as PptxChartData,
});

describe('the current chart element', () => {
	it('follows its series when a save or an undo reorders them', () => {
		const series = pickChartFormatTarget(chart(0, 1, 2), 'series:1');
		expect(series).toEqual({ elementId: 'c1', target: 'series:1', seriesIdx: 1 });
		expect(currentChartFormatTarget(series, chart(0, 2, 1))).toBe('series:2');
		expect(currentChartFormatTarget(series, chart(0, 1, 2))).toBe('series:1');
		const labels = pickChartFormatTarget(chart(0, 1, 2), 'dataLabels:2');
		expect(currentChartFormatTarget(labels, chart(0, 2, 1))).toBe('dataLabels:1');
	});

	it('falls back to the chart area, never to another series', () => {
		const series = pickChartFormatTarget(chart(0, 1, 2), 'series:1');
		expect(currentChartFormatTarget(series, chart(0, 2))).toBe('chartArea');
		expect(currentChartFormatTarget(series, chart(1, 1))).toBe('chartArea');
		expect(currentChartFormatTarget(series, { ...chart(0, 1), id: 'c2' })).toBe('chartArea');
		expect(currentChartFormatTarget(series, null)).toBe('chartArea');
	});

	it('keeps a series without an index by position until a save gives it one', () => {
		const added = pickChartFormatTarget(chart(0, undefined), 'series:1');
		expect(added.seriesIdx).toBeUndefined();
		expect(currentChartFormatTarget(added, chart(0, undefined))).toBe('series:1');
		expect(currentChartFormatTarget(added, chart(0, 1))).toBe('chartArea');
	});

	it('leaves other elements alone', () => {
		for (const key of ['legend', 'axis:1', 'dataLabels', 'chartArea'])
			expect(currentChartFormatTarget(pickChartFormatTarget(chart(0), key), chart(3))).toBe(key);
		expect(pickChartFormatTarget(chart(0), '').target).toBe('chartArea');
	});
});

describe('a picked chart mark', () => {
	const part = { role: 'dataPoint', seriesIndex: 1, pointIndex: 0 } as const;

	it('follows its series, and is dropped when the series is gone', () => {
		const picked = pickChartPart(chart(0, 1, 2).chartData, part);
		expect(currentChartPart(chart(0, 2, 1).chartData, picked)).toMatchObject({
			seriesIndex: 2,
			pointIndex: 0,
		});
		expect(currentChartPart(chart(0, 2).chartData, picked)).toBeNull();
		expect(currentChartPart(undefined, null)).toBeNull();
	});

	it('is the same object while nothing moved', () => {
		const picked = pickChartPart(chart(0, 1).chartData, part);
		expect(currentChartPart(chart(0, 1).chartData, picked)).toBe(picked);
		expect(pickChartPart(chart(0, undefined).chartData, part)).toBe(part);
	});
});
