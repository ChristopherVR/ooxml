import { expect, it } from 'vitest';
import type { ChartPptxElement } from '../core/types/elements';
import { renderStaticChart } from './static-chart';
import { usesStaticChart } from './static-chart-types';

const chart = (chartType: string) =>
	({
		id: 'c',
		type: 'chart',
		x: 0,
		y: 0,
		width: 400,
		height: 300,
		chartData: {
			chartType,
			categories: ['France', 'Germany'],
			series: [{ name: 'Sales', values: [3, 5] }],
		},
	}) as unknown as ChartPptxElement;

it('hands region maps to the shared chart painter', () => {
	const element = chart('regionMap');
	expect(usesStaticChart(element)).toBe(true);
	expect(renderStaticChart(element, undefined)).toContain('<svg');
});

it('draws axes and labels for a plain column chart', () => {
	const svg = renderStaticChart(chart('bar'), undefined) ?? '';
	expect(svg).toContain('France');
	expect(svg).toContain('Germany');
});

it.each([false, true])('draws the parents of a multi-level axis (switched off: %s)', (off) => {
	const element = chart('bar');
	Object.assign(element.chartData!, {
		categories: ['2025', '2026', '2026'],
		categoryLevels: [
			['2025', '2026', '2026'],
			['North', 'North', 'South'],
		],
		axes: [{ axisType: 'catAx', noMultiLevelLabels: off }],
		series: [{ name: 'Sales', values: [3, 5, 6] }],
	});
	const svg = renderStaticChart(element, undefined) ?? '';
	expect(svg.match(/>2026</g)).toHaveLength(2);
	expect(svg.match(/>North</g) ?? []).toHaveLength(off ? 0 : 1);
});
