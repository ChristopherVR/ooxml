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
});
