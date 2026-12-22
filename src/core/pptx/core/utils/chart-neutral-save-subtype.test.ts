import { describe, expect, it } from 'vitest';

import type { PptxChartData } from '../types';
import { planNeutralChartSave } from './chart-neutral-save-plan';
import { saveChartPartThroughNeutral } from './chart-neutral-save';

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const OF_PIE =
	`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<c:chartSpace xmlns:c="${C}"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>` +
	'<c:ofPieChart><c:ofPieType val="pie"/><c:varyColors val="1"/>' +
	'<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="4"/><c:pt idx="0"><c:v>4</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>2</c:v></c:pt><c:pt idx="3"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser>' +
	'<c:gapWidth val="100"/><c:splitType val="auto"/><c:secondPieSize val="75"/><c:serLines/></c:ofPieChart>' +
	'</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>';

const before = (): PptxChartData =>
	({
		chartType: 'ofPie',
		categories: [],
		series: [{ name: '', idx: 0, values: [4, 3, 2, 1] }],
		ofPieOptions: {
			ofPieType: 'pie',
			splitType: 'auto',
			secondPieSize: 75,
			serLines: true,
			gapWidth: 100,
		},
	}) as PptxChartData;

const edited = (edit: (chart: PptxChartData) => void) => {
	const chart = before();
	edit(chart);
	return chart;
};

describe('neutral save of chart group subtypes', () => {
	it('writes a pie of pie split, plot gap and series lines in schema order', () => {
		const saved = saveChartPartThroughNeutral(
			OF_PIE,
			before(),
			edited((chart) => {
				chart.ofPieOptions = {
					ofPieType: 'bar',
					splitType: 'cust',
					custSplit: [2, 3],
					secondPieSize: 40,
					serLines: false,
					gapWidth: 150,
				};
			}),
		);
		expect(saved).toBeDefined();
		expect(saved!.xml).toContain('<c:ofPieType val="bar"/><c:varyColors val="1"/>');
		expect(saved!.xml).toContain(
			'<c:gapWidth val="150"/><c:splitType val="cust"/><c:custSplit><c:secondPiePt val="2"/><c:secondPiePt val="3"/></c:custSplit><c:secondPieSize val="40"/></c:ofPieChart>',
		);
	});

	it('removes the elements of cleared pie of pie settings, keeping the required type', () => {
		const cleared = saveChartPartThroughNeutral(
			OF_PIE.replace('<c:ofPieType val="pie"/>', '<c:ofPieType val="bar"/>'),
			edited((chart) => (chart.ofPieOptions!.ofPieType = 'bar')),
			edited((chart) => delete chart.ofPieOptions),
		)!.xml;
		expect(cleared).toContain('<c:ofPieType val="pie"/>');
		for (const name of ['gapWidth', 'splitType', 'secondPieSize', 'serLines'])
			expect(cleared).not.toContain(`<c:${name}`);
		const partly = saveChartPartThroughNeutral(
			OF_PIE,
			before(),
			edited((chart) => {
				chart.ofPieOptions = { ofPieType: 'pie', splitType: 'auto', secondPieSize: 75 };
			}),
		)!.xml;
		expect(partly).toContain('<c:splitType val="auto"/><c:secondPieSize val="75"/></c:ofPieChart>');
	});

	it('removes a cleared bubble option', () => {
		const part = OF_PIE.replaceAll('ofPieChart', 'bubbleChart')
			.replace('<c:ofPieType val="pie"/>', '')
			.replaceAll('c:val>', 'c:yVal>')
			.replace(
				'<c:gapWidth val="100"/><c:splitType val="auto"/><c:secondPieSize val="75"/><c:serLines/>',
				'<c:bubbleScale val="50"/><c:showNegBubbles val="0"/><c:axId val="1"/><c:axId val="2"/>',
			);
		const { ofPieOptions: _options, ...chart } = before();
		const bubble = {
			...chart,
			chartType: 'bubble',
			bubbleOptions: { bubbleScale: 50, showNegativeBubbles: false },
		} as PptxChartData;
		const xml = saveChartPartThroughNeutral(part, bubble, {
			...bubble,
			bubbleOptions: { showNegativeBubbles: false },
		})!.xml;
		expect(xml).not.toContain('bubbleScale');
		expect(xml).toContain('<c:showNegBubbles val="0"/>');
	});

	it('claims the settings of the type a whole-chart switch ends with', () => {
		const pie = { ...before(), chartType: 'pie' } as PptxChartData;
		delete pie.ofPieOptions;
		const part = OF_PIE.replaceAll('ofPieChart', 'pieChart')
			.replace('<c:ofPieType val="pie"/>', '')
			.replace(
				'<c:gapWidth val="100"/><c:splitType val="auto"/><c:secondPieSize val="75"/><c:serLines/>',
				'<c:firstSliceAng val="0"/>',
			);
		const xml = saveChartPartThroughNeutral(part, pie, {
			...pie,
			chartType: 'ofPie',
			ofPieOptions: { ofPieType: 'bar', splitType: 'pos', splitPos: 2 },
		})!.xml;
		expect(xml).toContain('<c:ofPieType val="bar"/>');
		expect(xml).toContain('<c:splitType val="pos"/><c:splitPos val="2"/>');
	});

	it('leaves a subtype setting the chart type does not write to the object-tree path', () => {
		const bar = { ...before(), chartType: 'bar' } as PptxChartData;
		delete bar.ofPieOptions;
		expect(planNeutralChartSave(bar, { ...bar, radarStyle: 'filled' })).toBe(undefined);
		expect(planNeutralChartSave(bar, { ...bar, barShape: 'cone' })).toBe(undefined);
	});

	it('falls back when the shared operation refuses a value', () => {
		const saved = saveChartPartThroughNeutral(
			OF_PIE,
			before(),
			edited((chart) => {
				chart.ofPieOptions = { ...chart.ofPieOptions!, secondPieSize: 300 };
			}),
		);
		expect(saved).toBeUndefined();
	});
});
