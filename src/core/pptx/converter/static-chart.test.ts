import { expect, it } from 'vitest';
import type { PptxChartData } from '../core/types/chart';
import type { ChartPptxElement } from '../core/types/elements';
import {
	chartGridAddCategory,
	chartGridRemoveCategory,
	chartGridSetCategoryLabel,
} from '../core/utils/chart-grid-operations';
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

it('starts a parent again under another ancestor', () => {
	const element = chart('bar');
	const months = ['Jan', 'Feb', 'Jan', 'Feb'];
	Object.assign(element.chartData!, {
		categories: months,
		categoryLevels: [months, ['Q1', 'Q1', 'Q1', 'Q1'], ['2025', '2025', '2026', '2026']],
		series: [{ name: 'Sales', values: [3, 5, 6, 7] }],
	});
	const svg = renderStaticChart(element, undefined) ?? '';
	expect(svg.match(/>Q1</g)).toHaveLength(2);
	expect(svg.match(/>202[56]</g)).toEqual(['>2025<', '>2026<']);
});

it('draws edited categories under their parents, and labels set on their own without', () => {
	const element = chart('bar');
	const data: PptxChartData = Object.assign(element.chartData!, {
		categories: ['Jan', 'Feb', 'Mar'],
		categoryLevels: [
			['Jan', 'Feb', 'Mar'],
			['Q1', 'Q1', 'Q2'],
		],
		series: [{ name: 'Sales', values: [3, 5, 6] }],
	});
	const names = (chartData: PptxChartData | null) =>
		(
			renderStaticChart({ ...element, chartData: chartData! }, undefined)?.match(
				/>[^<>]+(?=<\/text>)/g,
			) ?? []
		).filter((text) => /[a-z]/i.test(text));
	expect(names(data)).toEqual(['>Jan', '>Feb', '>Mar', '>Q1', '>Q2']);
	expect(names(chartGridRemoveCategory(data, 0))).toEqual(['>Feb', '>Mar', '>Q1', '>Q2']);
	expect(names(chartGridSetCategoryLabel(data, 1, 'May'))).toEqual([
		...['>Jan', '>May', '>Mar'],
		...['>Q1', '>Q2'],
	]);
	expect(names(chartGridAddCategory(data))).toEqual([
		...['>Jan', '>Feb', '>Mar', '>Cat 4'],
		...['>Q1', '>Q2'],
	]);
	expect(names({ ...data, categories: ['A', 'B', 'C'] })).toEqual(['>A', '>B', '>C']);
});
