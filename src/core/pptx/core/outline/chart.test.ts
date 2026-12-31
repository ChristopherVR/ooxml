import { expect, it } from 'vitest';
import type { OutlineChart } from '../../../automation/outline-slide';
import { PresentationBuilder } from '../builders/sdk/PresentationBuilder';
import type { ChartPptxElement } from '../types';
import { addOutlineChart, namedAtEnds } from './chart';
import { chartAltText, chartNumberFormat } from './chart-text';
import { BODY } from './deck-grid';
import { DECK_DESIGNS } from './deck-designs';

const chart = (values: number[], extra: Partial<OutlineChart> = {}): OutlineChart => ({
	type: 'column',
	categories: values.map((_, i) => `C${i + 1}`),
	series: [{ name: 'Orders', values }],
	...extra,
});

async function build(input: OutlineChart) {
	const { handler, createSlide } = await PresentationBuilder.create();
	const builder = createSlide();
	addOutlineChart(builder, input, DECK_DESIGNS.business, BODY, 'Orders grew');
	handler.dispose();
	return builder.build().elements[0] as ChartPptxElement;
}

it.each([
	[[1200, 3], {}, '#,##0'],
	[[1.5, 2], {}, '#,##0.0'],
	[[42], { format: 'percent' }, '#,##0"%"'],
	[[0.42], { format: 'fraction' }, '0%'],
	[[1200], { format: 'currency' }, '"$"#,##0;-"$"#,##0'],
	[[4_200_000], { format: 'currency', scale: 'millions' }, '"$"#,##0.0,,"M";-"$"#,##0.0,,"M"'],
	[[12_000], { scale: 'thousands' }, '#,##0,"K"'],
	[[5], { format: 'currency', currency: 'EUR' }, '"EUR\u00A0"#,##0;-"EUR\u00A0"#,##0'],
] as [number[], Partial<OutlineChart>, string][])('formats %j with %j', (values, extra, code) => {
	expect(chartNumberFormat(chart(values, extra))).toBe(code);
});

it('labels a few points directly and drops the axis, gridlines and legend', async () => {
	const { chartData } = await build(chart([26, 43]));
	expect(chartData?.style?.hasLegend).toBe(false);
	const axis = chartData?.axes?.find((entry) => entry.axisType === 'valAx');
	expect(axis?.deleted).toBe(true);
	expect(chartData?.title).toBe('Orders');
});

it('keeps the axis for many points', async () => {
	const { chartData } = await build(chart(Array.from({ length: 20 }, (_, i) => i)));
	expect(chartData?.axes?.find((entry) => entry.axisType === 'valAx')?.deleted).not.toBe(true);
});

it('gives the highlighted category the accent and quiets the rest', async () => {
	const { chartData } = await build(chart([1, 2, 3], { highlight: 'C2' }));
	const colors = chartData!.series[0]!.dataPoints!.map((point) => point.spPr?.fillColor);
	expect(colors[1]?.toUpperCase()).toBe(DECK_DESIGNS.business.colors.accent1);
	expect(colors[0]).toBe(colors[2]);
	expect(colors[0]).not.toBe(colors[1]);
});

it('turns columns with long names into bars, first name on top', async () => {
	const categories = [
		'Customer support response time and quality',
		'Billing',
		'Training',
		'Onboarding',
	];
	const { chartData } = await build(chart([1, 2, 3, 4], { categories }));
	expect(chartData?.barDirection).toBe('bar');
	expect(chartData?.axes?.find((entry) => entry.axisType === 'catAx')?.orientation).toBe('maxMin');
});

it('names lines at their ends unless they end too close together', () => {
	const lines = (a: number, b: number) =>
		chart([1, a], {
			type: 'line',
			series: [
				{ name: 'North', values: [1, a] },
				{ name: 'South', values: [1, b] },
			],
		});
	expect(namedAtEnds(lines(10, 5))).toBe(true);
	expect(namedAtEnds(lines(10, 9.9))).toBe(false);
});

it('writes only the last value of a highlighted line', async () => {
	const { chartData } = await build(
		chart([1, 2, 9], {
			type: 'line',
			series: [
				{ name: 'North', values: [1, 2, 9] },
				{ name: 'South', values: [1, 2, 3] },
			],
			highlight: 'North',
		}),
	);
	expect(chartData?.series.map((s) => s.dataLabels?.map((l) => [l.idx, l.showVal]))).toEqual([
		[[2, true]],
		[[2, false]],
	]);
	expect(chartData?.series[0]?.dataLabelOptions?.showValue).toBe(false);
});

it('describes the data for screen readers', () => {
	expect(chartAltText(chart([26, 43]), 'Orders grew')).toBe(
		'Column chart: Orders grew. Orders: C1 26, C2 43.',
	);
});
