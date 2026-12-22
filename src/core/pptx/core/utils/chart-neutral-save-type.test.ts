import { describe, expect, it } from 'vitest';
import { columnChart } from '../../../chart/edit/test-support/column-chart';
import { parseChartSpace, writeChartSpace } from '../../../chart/index';
import type { PptxChartData } from '../types';
import { saveChartPartThroughNeutral } from './chart-neutral-save';
import type { NeutralChartEdit } from './chart-neutral-save-plan';
import { planNeutralChartType } from './chart-neutral-save-type';
import { same } from './chart-neutral-save-common';

const chart = (): PptxChartData =>
	({
		chartType: 'bar',
		categories: ['North', 'South', 'East'],
		series: [
			{ name: 'Plan', values: [10, 20, 30] },
			{ name: 'Actual', values: [12, 18, 33] },
		],
	}) as PptxChartData;
describe('classic per-series type save plan', () => {
	it('claims a combo override and its return to the default chart family', () => {
		const before = chart(),
			after = structuredClone(before),
			edits: NeutralChartEdit[] = [];
		after.series[1]!.seriesChartType = 'line';
		const probe = structuredClone(after);
		planNeutralChartType(before, probe, edits);
		expect(same(before, probe)).toBe(true);
		let space = columnChart();
		for (const edit of edits) space = edit(space);
		expect(space.plotArea.groups.map((group) => group.kind)).toEqual(['bar', 'line']);
		const reset: NeutralChartEdit[] = [];
		planNeutralChartType(after, structuredClone(before), reset);
		for (const edit of reset) space = edit(space);
		expect(space.plotArea.groups.map((group) => group.kind)).toEqual(['bar']);
	});
	it('claims the SDK promotion to combo, converting only the series whose type changed', () => {
		const before = chart(),
			after = structuredClone(before),
			edits: NeutralChartEdit[] = [];
		// What `setChartSeriesChartType(element, 1, 'scatter')` leaves in the model.
		after.chartType = 'combo';
		after.series[0]!.seriesChartType = 'bar';
		after.series[1]!.seriesChartType = 'scatter';
		const probe = structuredClone(after);
		planNeutralChartType(before, probe, edits);
		expect(same(before, probe)).toBe(true);
		let space = columnChart();
		for (const edit of edits) space = edit(space);
		expect(space.plotArea.groups.map((group) => group.element)).toEqual([
			'barChart',
			'scatterChart',
		]);
		expect(space.plotArea.groups[1]!.axisIds).toEqual(space.plotArea.groups[0]!.axisIds);
	});
	it('reapplies explicit combo overrides after a whole-chart type change', () => {
		const before = chart(),
			after = structuredClone(before),
			edits: NeutralChartEdit[] = [];
		after.chartType = 'line';
		after.series[1]!.seriesChartType = 'bar';
		const probe = structuredClone(after);
		planNeutralChartType(before, probe, edits);
		expect(same(before, probe)).toBe(true);
		let space = columnChart();
		for (const edit of edits) space = edit(space);
		expect(space.plotArea.groups.map((group) => group.kind)).toEqual(['line', 'bar']);
	});
	it('claims the cleared settings of the type a whole-chart switch leaves', () => {
		const before = {
			...chart(),
			chartType: 'ofPie',
			series: [chart().series[0]!],
			ofPieOptions: { ofPieType: 'pie', splitType: 'pos', splitPos: 2 },
		} as PptxChartData;
		const probe = structuredClone(before);
		probe.chartType = 'bar';
		probe.barDirection = 'bar';
		delete probe.ofPieOptions;
		const edits: NeutralChartEdit[] = [];
		planNeutralChartType(before, probe, edits);
		expect(same(before, probe)).toBe(true);
		expect(edits).toHaveLength(1);
	});
	it('saves a series taken out of the inside of a stack as one stack and one line group', () => {
		const source = columnChart();
		const group = source.plotArea.groups[0]!;
		group.grouping = 'stacked';
		group.overlap = 100;
		group.series.push({ ...structuredClone(group.series[1]!), index: 2, order: 2 });
		const before = { ...chart(), grouping: 'stacked' } as PptxChartData;
		before.series = [
			{ ...before.series[0]!, idx: 0 },
			{ ...before.series[1]!, idx: 1 },
			{ ...before.series[1]!, idx: 2 },
		];
		const after = structuredClone(before);
		after.series[1]!.seriesChartType = 'line';
		const saved = saveChartPartThroughNeutral(writeChartSpace(source), before, after)!;
		const { groups } = parseChartSpace(saved.xml).chartSpace.plotArea;
		expect(groups.map((item) => [item.kind, item.series.map((series) => series.order)])).toEqual([
			['bar', [0, 2]],
			['line', [1]],
		]);
	});
	it('saves data listed for joined groups over a part that still has them apart', () => {
		const source = columnChart();
		const [group] = source.plotArea.groups;
		const [plan, actual] = group!.series;
		// The part: columns 0 and 2, then a line 1. The data comes from a file where all are columns.
		source.plotArea.groups = [
			{ ...group!, series: [plan!, { ...structuredClone(actual!), index: 2, order: 2 }] },
			{ ...structuredClone(group!), kind: 'line', element: 'lineChart', series: [actual!] },
		];
		const named = (idx: number, values: number[], seriesChartType?: 'line') => ({
			name: `S${idx}`,
			values,
			idx,
			...(seriesChartType ? { seriesChartType } : {}),
		});
		const before = {
			...chart(),
			series: [named(0, [10, 20, 30]), named(2, [12, 18, 33]), named(1, [12, 18, 33], 'line')],
		} as PptxChartData;
		const after = structuredClone(before);
		after.series = [named(0, [10, 20, 30]), named(1, [7, 8, 9], 'line'), named(2, [12, 18, 33])];
		const saved = saveChartPartThroughNeutral(writeChartSpace(source), before, after)!;
		const values = parseChartSpace(saved.xml).chartSpace.plotArea.groups.map((item) =>
			item.series.map((series) => [
				series.index,
				series.values?.cache?.points.map((point) => Number(point.value)),
			]),
		);
		expect(values).toEqual([
			[
				[0, [10, 20, 30]],
				[2, [12, 18, 33]],
			],
			[[1, [7, 8, 9]]],
		]);
		// The caller's data still has its own order, and learns the part's.
		expect(after.series.map(({ idx }) => idx)).toEqual([0, 1, 2]);
		expect(saved.seriesIndexes).toEqual([0, 1, 2]);
		expect(saved.seriesOrder).toEqual([0, 2, 1]);
	});
});
