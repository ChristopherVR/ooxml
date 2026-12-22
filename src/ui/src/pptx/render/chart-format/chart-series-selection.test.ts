import type { PptxChartData } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import type { ChartViewModel } from '../chart-view-model-types';
import {
	currentChartFormatTarget,
	currentChartPart,
	movedChartSeries,
	pickChartFormatTarget,
	pickChartPart,
	pickChartSeries,
	shownChartSeries,
	withChartPartIndexes,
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
		expect(series).toEqual({
			elementId: 'c1',
			target: 'series:1',
			seriesIdx: 1,
			seriesCount: 3,
		});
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

	it('keeps a series without an index by position, also when a save gives it one', () => {
		const added = pickChartFormatTarget(chart(0, undefined), 'series:1');
		expect(added.seriesIdx).toBeUndefined();
		expect(currentChartFormatTarget(added, chart(0, undefined))).toBe('series:1');
		expect(currentChartFormatTarget(added, chart(0, 1))).toBe('series:1');
		expect(currentChartFormatTarget(added, chart(0, 1, 2))).toBe('chartArea');
		expect(currentChartFormatTarget(added, chart(0))).toBe('chartArea');
	});

	it('keeps the picked position where series share an index', () => {
		for (const position of [0, 1]) {
			const picked = pickChartFormatTarget(chart(4, 4, 2), `series:${position}`);
			expect(currentChartFormatTarget(picked, chart(4, 4, 2))).toBe(`series:${position}`);
			expect(currentChartFormatTarget(picked, chart(2, 4, 4))).toBe(
				position === 1 ? 'series:1' : 'chartArea',
			);
		}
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

describe('a drawn chart mark', () => {
	it('carries the index of its series', () => {
		const vm = {
			primitives: [
				{ kind: 'rect', part: { role: 'dataPoint', seriesIndex: 1, pointIndex: 0 } },
				{ kind: 'line' },
			],
		} as unknown as ChartViewModel;
		const { primitives } = withChartPartIndexes(vm, chart(3, 7).chartData);
		expect(primitives[0]).toMatchObject({ part: { seriesIndex: 1, seriesIdx: 7 } });
		expect(primitives[1]).toBe(vm.primitives[1]);
		expect(withChartPartIndexes(vm, chart(undefined, undefined).chartData)).toBe(vm);
	});
});

describe('the series of a panel', () => {
	const list = (...ids: (number | undefined)[]) => chart(...ids).chartData.series;

	it('stays picked when it moves, and gives way to the nearest one when it is gone', () => {
		const picked = pickChartSeries(list(0, 1, 2), 2);
		expect(shownChartSeries(list(0, 1, 2), null)).toBe(0);
		expect(shownChartSeries(list(2, 0, 1), picked)).toBe(0);
		expect(shownChartSeries(list(0, 1), picked)).toBe(1);
		expect(shownChartSeries([], picked)).toBe(0);
	});

	it('is edited where the model has it now, or not at all', () => {
		const shown = list(0, 1, 2);
		expect(movedChartSeries(shown, 1, shown)).toBe(1);
		expect(movedChartSeries(shown, 1, list(0, 2, 1))).toBe(2);
		expect(movedChartSeries(shown, 1, list(0, 2))).toBeUndefined();
		expect(movedChartSeries(shown, 5, shown)).toBeUndefined();
		expect(movedChartSeries(shown, 1, undefined)).toBeUndefined();
	});
});
