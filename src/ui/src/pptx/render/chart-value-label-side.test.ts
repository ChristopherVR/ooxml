import type { ChartPptxElement, PptxChartAxisFormatting, PptxChartData } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { buildCartesianViewModel } from './chart-cartesian';
import type { SvgRect } from './chart-view-model';

const element = {
	type: 'chart',
	id: 'c1',
	x: 0,
	y: 0,
	width: 480,
	height: 320,
} as ChartPptxElement;

function chart(
	barDirection: 'bar' | 'col',
	orientation: 'minMax' | 'maxMin',
	tickLblPos: PptxChartAxisFormatting['tickLblPos'],
): PptxChartData {
	return {
		chartType: 'bar',
		barDirection,
		grouping: 'stacked',
		categories: ['Alpha', 'Bravo', 'Charlie'],
		series: [{ name: 'S1', values: [20, 30, 40] }],
		axes: [
			{
				axisType: 'catAx',
				axisId: 1,
				crossAxisId: 2,
				axPos: barDirection === 'bar' ? 'l' : 'b',
				orientation,
			},
			{
				axisType: 'valAx',
				axisId: 2,
				crossAxisId: 1,
				axPos: barDirection === 'bar' ? 'b' : 'l',
				min: 0,
				max: 100,
				majorUnit: 50,
				tickLblPos,
			},
		],
	} as PptxChartData;
}

const build = (data: PptxChartData) =>
	buildCartesianViewModel(element, data, data.categories, 'bar');
const valueLabel = (vm: ReturnType<typeof build>) =>
	vm.axisLabels.find(({ text }) => text === '100');

// PowerPoint (#690): nextTo and low at the low end of the category axis, high at its high end,
// and a maxMin category axis swaps the two ends.
describe('value axis label side on screen (#690)', () => {
	it.each([
		['minMax', 'nextTo', 'bottom'],
		['minMax', 'high', 'top'],
		['maxMin', 'high', 'bottom'],
		['maxMin', 'nextTo', 'top'],
		['maxMin', 'low', 'top'],
	] as const)('puts bar value labels for %s %s at the %s', (orientation, position, side) => {
		const vm = build(chart('bar', orientation, position));
		const y = valueLabel(vm)?.y ?? NaN;
		const bars = vm.primitives.filter((p): p is SvgRect => p.kind === 'rect');
		const top = Math.min(...bars.map((bar) => bar.y));
		const bottom = Math.max(...bars.map((bar) => bar.y + bar.h));
		if (side === 'top') expect(y).toBeLessThan(top);
		else expect(y).toBeGreaterThan(bottom);
	});

	it.each([
		['minMax', 'nextTo', 'left'],
		['minMax', 'high', 'right'],
		['maxMin', 'high', 'left'],
		['maxMin', 'nextTo', 'right'],
	] as const)('puts column value labels for %s %s on the %s', (orientation, position, side) => {
		const vm = build(chart('col', orientation, position));
		const label = valueLabel(vm);
		if (side === 'left') {
			expect(label?.textAnchor).toBe('end');
			expect(label?.x ?? NaN).toBeLessThan(80);
		} else {
			expect(label?.textAnchor).toBe('start');
			expect((label?.x ?? NaN) + 30).toBeLessThan(480);
			expect(label?.x ?? NaN).toBeGreaterThan(400);
		}
	});

	it.each([
		['minMax', ['Charlie', 'Bravo', 'Alpha']],
		['maxMin', ['Alpha', 'Bravo', 'Charlie']],
	] as const)('lists %s bar categories from the top as PowerPoint does', (orientation, order) => {
		const vm = build(chart('bar', orientation, 'nextTo'));
		const byTop = [...vm.categoryLabels].sort((a, b) => a.y - b.y).map(({ text }) => text);
		expect(byTop).toEqual(order);
		const bars = vm.primitives.filter((p): p is SvgRect => p.kind === 'rect');
		const barTop = (index: number) => bars.find((bar) => bar.part?.pointIndex === index)?.y ?? NaN;
		const labelY = (text: string) => vm.categoryLabels.find((l) => l.text === text)?.y ?? NaN;
		// Each bar sits in its own category's band.
		for (const [index, text] of ['Alpha', 'Bravo', 'Charlie'].entries()) {
			expect(Math.abs(barTop(index) - labelY(text))).toBeLessThan(40);
		}
	});
});
