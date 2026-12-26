/**
 * Titles and tick labels with a custom angle or text direction (`a:bodyPr/@rot`, `@vert`): the
 * turn each text gets and the room the plot leaves for its turned box.
 */
import type { ChartPptxElement, PptxChartData } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { planAxisTitles } from './chart-axis-title-layout';
import { fitTextToWidth, stackedLetterColumns, turnedTextBlock } from './chart-turned-text';
import { buildChartViewModel, computePlotLayout } from './chart-view-model';
import type { ChartViewModel, SvgText } from './chart-view-model';

const WIDTH = 440;
const HEIGHT = 280;

function chart(extra: Partial<PptxChartData> = {}): PptxChartData {
	return {
		chartType: 'bar',
		barDirection: 'col',
		categories: ['North', 'South', 'East region', 'West'],
		series: [{ name: 'Sales', values: [12, 30, 22, 41] }],
		title: 'Quarterly',
		style: { hasTitle: true },
		axes: [
			{ axisType: 'catAx', axPos: 'b', axisId: 1, crossAxisId: 2, titleText: 'Region' },
			{ axisType: 'valAx', axPos: 'l', axisId: 2, crossAxisId: 1, titleText: 'Millions' },
		],
		...extra,
	} as PptxChartData;
}

function withAxes(cat: object, val: object, extra: Partial<PptxChartData> = {}): PptxChartData {
	const data = chart(extra);
	const [first, second] = data.axes!;
	return {
		...data,
		axes: [
			{ ...first!, ...cat },
			{ ...second!, ...val },
		],
	};
}

const model = (data: PptxChartData): ChartViewModel =>
	buildChartViewModel({
		type: 'chart',
		id: 'c1',
		x: 0,
		y: 0,
		width: WIDTH,
		height: HEIGHT,
		chartData: data,
	} as unknown as ChartPptxElement);

const layout = (data: PptxChartData) =>
	computePlotLayout(WIDTH, HEIGHT, data, true, { axisTitles: 'columns' });

const texts = (vm: ChartViewModel): SvgText[] =>
	vm.primitives.filter((node): node is SvgText => node.kind === 'text');
const titled = (vm: ChartViewModel, text: string): SvgText =>
	texts(vm).find((node) => node.text === text)!;

describe('axis titles', () => {
	it('keeps the category title clear of the tick labels', () => {
		const vm = model(chart());
		const title = titled(vm, 'Region');
		expect(title.transform).toBeUndefined();
		for (const label of vm.categoryLabels) {
			expect(title.y - title.fontSize).toBeGreaterThan(label.y);
		}
		expect(title.y).toBeLessThan(HEIGHT);
	});

	it('runs a value title up the side unless the file turns it', () => {
		expect(titled(model(chart()), 'Millions').transform).toMatch(/^rotate\(-90, /u);
		expect(
			titled(model(withAxes({}, { titleOrientation: { angle: 0 } })), 'Millions').transform,
		).toBeUndefined();
		expect(
			titled(model(withAxes({}, { titleOrientation: { angle: 90 } })), 'Millions').transform,
		).toMatch(/^rotate\(90, /u);
	});

	it('reserves the band of the turned box', () => {
		const plain = layout(chart());
		const level = layout(withAxes({}, { titleOrientation: { angle: 0 } }));
		expect(level.plotLeft).toBeGreaterThan(plain.plotLeft + 20);
		expect(level.plotBottom).toBe(plain.plotBottom);
		const upright = layout(withAxes({ titleOrientation: { angle: -90 } }, {}));
		const slanted = layout(withAxes({ titleOrientation: { angle: -45 } }, {}));
		expect(upright.plotBottom).toBeLessThan(slanted.plotBottom);
		expect(slanted.plotBottom).toBeLessThan(plain.plotBottom);
		expect(upright.plotLeft).toBe(plain.plotLeft);
	});

	it('stacks the letters of wordArtVert', () => {
		const vm = model(withAxes({}, { titleOrientation: { angle: 0, stacked: 'ltr' } }));
		const letters = texts(vm).filter((node) => node.text.length === 1);
		expect(letters.map((node) => node.text).join('')).toBe('Millions');
		expect(new Set(letters.map((node) => node.x)).size).toBe(1);
		const ys = letters.map((node) => node.y);
		expect([...ys].sort((a, b) => a - b)).toEqual(ys);
	});

	it('wraps a long turned title so the plot keeps half of the chart', () => {
		const titleText = 'A very long value axis title '.repeat(12).trim();
		const long = layout(withAxes({}, { titleText, titleOrientation: { angle: 0 } }));
		expect(long.plotLeft).toBeLessThan(WIDTH * 0.65);
		expect(
			texts(model(withAxes({}, { titleText, titleOrientation: { angle: 0 } }))).length,
		).toBeGreaterThan(2);
	});

	it('draws the titles of a transposed bar chart on their own sides', () => {
		const vm = model(
			withAxes({ axPos: 'l' }, { axPos: 'b', titleOrientation: { angle: -30 } }, {
				barDirection: 'bar',
			} as Partial<PptxChartData>),
		);
		expect(titled(vm, 'Region').transform).toMatch(/^rotate\(-90, /u);
		expect(titled(vm, 'Millions').transform).toMatch(/^rotate\(-30, /u);
		expect(titled(vm, 'Region').x).toBeLessThan(titled(vm, 'Millions').x);
	});

	it('tells the two value axes of a scatter chart apart', () => {
		const plans = planAxisTitles(
			{
				axes: [
					{ axisType: 'valAx', axPos: 'b', titleText: 'X' },
					{ axisType: 'valAx', axPos: 'l', titleText: 'Y' },
				],
			},
			{ width: WIDTH, height: HEIGHT },
		);
		expect(plans.map((plan) => [plan.axis.titleText, plan.side])).toEqual([
			['X', 'b'],
			['Y', 'l'],
		]);
	});

	it('keeps room right of the plot for a level secondary title', () => {
		const secondary = (titleOrientation?: { angle: number }) =>
			computePlotLayout(
				WIDTH,
				HEIGHT,
				chart({
					axes: [
						...chart().axes!,
						{ axisType: 'valAx', axPos: 'r', axisId: 4, titleText: 'Units', titleOrientation },
					],
				}),
				true,
				{ axisTitles: 'columns', hasSecondaryValueAxis: true },
			).plotRight;
		expect(secondary({ angle: 0 })).toBeLessThan(secondary());
	});
});

describe('tick labels', () => {
	const formatted = (text: object, index = 0, extra: Partial<PptxChartData> = {}) =>
		chart({ elementFormats: { [`axis:${index}`]: { text } }, ...extra } as Partial<PptxChartData>);

	it('hangs slanted category labels from the plot and keeps room for them', () => {
		const data = formatted({ rotation: -45 });
		expect(layout(data).plotBottom).toBeLessThan(layout(chart()).plotBottom);
		const { categoryLabels } = model(data);
		for (const label of categoryLabels) {
			expect(label.textAnchor).toBe('end');
			expect(label.transform).toMatch(/^rotate\(-45, /u);
		}
		expect(model(formatted({ rotation: 45 })).categoryLabels[0]!.textAnchor).toBe('start');
	});

	it('cuts a label that is too long for its band', () => {
		const name = 'A category with a very long name '.repeat(6);
		const data = formatted({ direction: 'vert270' }, 0, { categories: [name, 'B', 'C', 'D'] });
		expect(model(data).categoryLabels[0]!.text).toMatch(/…$/u);
		expect(layout(data).plotHeight).toBeGreaterThan(HEIGHT * 0.2);
	});

	it('centres quarter-turned value labels on their gridlines', () => {
		const level = model(chart()).axisLabels;
		const turned = model(formatted({ direction: 'vert' }, 1)).axisLabels;
		expect(turned[0]!.textAnchor).toBe('middle');
		turned.forEach((node, index) => expect(node.y).toBeCloseTo(level[index]!.y, 1));
	});

	it('turns the labels of the scatter axis that was formatted', () => {
		const data = chart({
			chartType: 'scatter',
			categories: ['1', '2', '3', '4'],
			axes: [
				{ axisType: 'valAx', axPos: 'b', axisId: 1, crossAxisId: 2 },
				{ axisType: 'valAx', axPos: 'l', axisId: 2, crossAxisId: 1 },
			],
			elementFormats: { 'axis:0': { text: { rotation: -90 } } },
		});
		const vm = model(data);
		expect(vm.categoryLabels.every((node) => node.transform)).toBe(true);
		expect(vm.axisLabels.some((node) => node.transform)).toBe(false);
	});

	it('does not turn the secondary axis title with its labels', () => {
		const data = chart({
			series: [
				{ name: 'A', values: [1, 2, 3, 4], axisId: 2 },
				{ name: 'B', values: [10, 20, 30, 40], axisId: 4 },
			],
			axes: [
				...chart().axes!,
				{ axisType: 'valAx', axPos: 'r', axisId: 4, crossAxisId: 1, titleText: 'Units' },
			],
			elementFormats: { 'axis:2': { text: { rotation: 45 } } },
		});
		const title = model(data).secondaryAxisLabels!.find((node) => node.text === 'Units');
		expect(title!.transform).toMatch(/^rotate\(-90, /u);
	});
});

describe('the chart title', () => {
	const turned = (text: object, extra: Partial<PptxChartData> = {}) =>
		chart({ elementFormats: { title: { text } }, ...extra } as Partial<PptxChartData>);

	it('has no turn when the file or the pane leaves it level', () => {
		expect(model(chart()).titleTurn).toBeUndefined();
		expect(model(turned({ rotation: 0 })).titleTurn).toBeUndefined();
	});

	it('turns about the middle of its box and lowers the plot', () => {
		const data = turned({ rotation: -90 });
		const vm = model(data);
		expect(vm.titleTurn?.transform).toBe(
			`rotate(-90, ${vm.titleTurn!.centerX}, ${vm.titleTurn!.centerY})`,
		);
		expect(layout(data).plotTop).toBeGreaterThan(layout(chart()).plotTop + 20);
	});

	it('stacks upright letters with a writing mode', () => {
		expect(model(turned({ direction: 'wordArtVert' })).titleTurn).toMatchObject({
			writingMode: 'vertical-lr',
			textOrientation: 'upright',
		});
	});

	it('puts the corner of the turned box where a manual layout says', () => {
		const { titleTurn } = model(
			turned(
				{ rotation: -45 },
				{ layouts: { title: { xMode: 'edge', yMode: 'edge', x: 0.1, y: 0.05 } } },
			),
		);
		expect(titleTurn!.centerX - titleTurn!.width / 2).toBeCloseTo(WIDTH * 0.1, 1);
		expect(titleTurn!.centerY - titleTurn!.height / 2).toBeCloseTo(HEIGHT * 0.05, 1);
	});
});

describe('turned text', () => {
	it('swaps the box at a quarter turn', () => {
		const level = turnedTextBlock('Label', 10, { angle: 0 });
		const upright = turnedTextBlock('Label', 10, { angle: 90 });
		expect(upright.width).toBeCloseTo(level.height);
		expect(upright.height).toBeCloseTo(level.width);
	});

	it('bounds the letters of a stacked text', () => {
		const letters = stackedLetterColumns('x'.repeat(100_000), Infinity, 10).flat();
		expect(letters.length).toBeLessThanOrEqual(120);
		expect(letters.at(-1)).toBe('…');
	});

	it('leaves a text that fits alone', () => {
		expect(fitTextToWidth('Short', 500, 10)).toBe('Short');
	});
});
