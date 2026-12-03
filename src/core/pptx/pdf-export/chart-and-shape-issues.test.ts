import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { referenceFonts } from '../../docx/pdf-export/__fixtures__/word-reference/reference';
import type { ChartPptxElement, PptxChartData, PptxData, PptxElement } from '../core/types';
import { exportPptxPdf, type PptxPdfOptions } from './index';

const px = (points: number) => points / 0.75;
const theme = (latin: string): PptxData['theme'] => ({
	fontScheme: { majorFont: { latin }, minorFont: { latin } },
});

async function render(elements: PptxElement[], options?: PptxPdfOptions, latin?: string) {
	const { bytes, report } = await exportPptxPdf(
		{
			width: 960,
			height: 540,
			slides: [{ id: 's', rId: 'rId1', slideNumber: 1, elements }],
			...(latin ? { theme: theme(latin) } : {}),
		},
		options,
	);
	expect(report.omitted).toEqual([]);
	return (await openPdf(bytes)).page(0, { images: true });
}

function chart(overrides: Partial<PptxChartData>): ChartPptxElement {
	return {
		id: 'chart',
		type: 'chart',
		x: px(36),
		y: px(36),
		width: px(432),
		height: px(250),
		chartData: {
			chartType: 'bar',
			categories: ['Alpha', 'Bravo', 'Charlie'],
			series: [{ name: 'Series', values: [20, 30, 40] }],
			style: { hasTitle: false, hasLegend: false },
			...overrides,
		},
	};
}

it.each(['nextTo', 'high'] as const)(
	'keeps the horizontal bar value labels in the chart frame (%s, #680)',
	async (tickLblPos) => {
		const page = await render([
			chart({
				barDirection: 'bar',
				axes: [
					{ axisType: 'catAx', fontSize: 10, fontFamily: 'Arial' },
					{
						axisType: 'valAx',
						min: 0,
						max: 100,
						majorUnit: 25,
						tickLblPos,
						fontSize: 10,
						fontFamily: 'Arial',
						numFmt: { formatCode: '0"%"', sourceLinked: false },
					},
				],
			}),
		]);
		const last = page.spans.find(({ text }) => text === '100%');
		expect(last).toBeDefined();
		expect((last?.x ?? 0) + (last?.width ?? 0)).toBeLessThan(465);
		expect((last?.x ?? 0) + (last?.width ?? 0) / 2).toBeCloseTo(444.3, -1);
	},
);

it('prints styled primary axis strokes and omits an explicitly invisible secondary axis (#681)', async () => {
	const page = await render([
		chart({
			chartType: 'combo',
			series: [
				{ name: 'Columns', values: [20, 30, 40], seriesChartType: 'bar', axisId: 2 },
				{ name: 'Line', values: [1, 2, 3], seriesChartType: 'line', axisId: 4 },
			],
			axes: [
				{
					axisType: 'catAx',
					axisId: 1,
					crossAxisId: 2,
					spPr: { strokeWidth: 3, strokeColor: '#ff0000' },
				},
				{
					axisType: 'valAx',
					axisId: 2,
					crossAxisId: 1,
					spPr: { strokeWidth: 3, strokeColor: '#0000ff' },
				},
				{ axisType: 'catAx', axisId: 3, crossAxisId: 4, deleted: true },
				{ axisType: 'valAx', axisId: 4, crossAxisId: 3, spPr: { lineNoFill: true } },
			],
		}),
	]);
	for (const stroke of ['#ff0000', '#0000ff'])
		expect(page.rules.find(({ strokeColor }) => strokeColor === stroke)?.lineWidth).toBeCloseTo(3);
	const categoryAxis = page.rules.find(({ strokeColor }) => strokeColor === '#ff0000');
	expect(
		page.spans.some(({ text, x }) => x > (categoryAxis?.x1 ?? Infinity) && /^\d/u.test(text)),
	).toBe(true);
	expect(
		page.rules.some(
			({ x0, x1, y0, y1, strokeColor }) => strokeColor === '#bfbfbf' && x0 === x1 && y1 - y0 > 100,
		),
	).toBe(false);
});

it.each(['[<9]"";0"%"', '[>=9]0"%";""'])(
	'prints the visible chart data labels for %s (#682)',
	async (numberFormat) => {
		const page = await render([
			chart({
				grouping: 'stacked',
				series: [
					{
						name: 'Series',
						values: [37, 8, 15],
						dataLabelOptions: { showValue: true, numberFormat },
					},
				],
			}),
		]);
		const labels = page.spans.map(({ text }) => text);
		expect(labels.filter((text) => text.endsWith('%'))).toEqual(['37%', '15%']);
		expect(labels).not.toContain('8');
	},
);

it('draws a 16-point line marker with a 16-point diameter (#683)', async () => {
	const page = await render([
		chart({
			chartType: 'line',
			series: [
				{
					name: 'Series',
					values: [20, 30, 40],
					marker: {
						symbol: 'circle',
						size: 16,
						spPr: { fillColor: '#e4572e', strokeColor: '#ffffff', strokeWidth: 1.5 },
					},
				},
			],
		}),
	]);
	const markers = page.paths?.filter(({ fill }) => fill === '#e4572e') ?? [];
	expect(markers).toHaveLength(3);
	for (const { x0, x1 } of markers) expect(x1 - x0).toBeCloseTo(16, 1);
});

it('gives each sparse category label its neighbouring empty bands (#684)', async () => {
	const months = [
		'Jan',
		'Feb',
		'Mar',
		'Apr',
		'May',
		'Jun',
		'Jul',
		'Aug',
		'Sep',
		'Oct',
		'Nov',
		'Dec',
	];
	const categories = Array.from({ length: 52 }, (_, i) =>
		i % 4 === 0 ? (months[i / 4] ?? '') : '',
	);
	const page = await render([
		{
			...chart({
				chartType: 'line',
				categories,
				series: [{ name: 'Series', values: categories.map((_, index) => index % 10) }],
				axes: [{ axisType: 'catAx', fontSize: 10, fontFamily: 'Arial' }],
			}),
			width: px(624),
		},
	]);
	expect(page.spans.map(({ text }) => text).filter((text) => months.includes(text))).toEqual(
		months,
	);
});

it.each(['Calibri', 'Arial'])(
	'uses the explicitly supplied category font on a %s theme (#685)',
	async (latin) => {
		const fonts = referenceFonts().filter(
			({ family, bold }) => family === 'Carlito' || (family === 'Liberation Sans' && !bold),
		);
		const supplied = fonts.map((font) => ({
			...font,
			family: font.family === 'Carlito' ? latin : 'Tahoma',
		}));
		const chartElement = chart({
			axes: [{ axisType: 'catAx', fontFamily: 'Tahoma', fontSize: 14 }],
		});
		const page = await render([chartElement], { fonts: supplied }, latin);
		expect(page.spans.find(({ text }) => text === 'Alpha')?.font.family).toBe('Tahoma');
	},
);

it.each([
	['Lorem ipsum on-demand', ['Lorem ipsum on-', 'demand']],
	['Lorem ipsum ondemand', ['Lorem ipsum', 'ondemand']],
] as const)('wraps %s at a permitted break (#686)', async (text, expected) => {
	const page = await render([
		{
			type: 'text',
			id: 'title',
			x: 48,
			y: 48,
			width: px(170),
			height: px(90),
			text,
			textStyle: { fontFamily: 'Arial', fontSize: px(20), bodyInsetLeft: 0, bodyInsetRight: 0 },
		},
	]);
	expect(page.spans.map((span) => span.text)).toEqual(expected);
});

it.each([
	['roundRect', 50000, 0, 41.27202],
	['roundRect', 16667, 0, 37.75738],
	['rect', 50000, 0, 36],
	['roundRect', 50000, 18, 59.27202],
	['rect', 50000, 18, 54],
] as const)(
	'insets text in %s with adjustment %i and an authored inset of %i pt (#687)',
	async (shapeType, adj, inset, x) => {
		const page = await render([
			{
				type: 'shape',
				id: 'pill',
				shapeType,
				shapeAdjustments: { adj },
				x: px(36),
				y: px(36),
				width: px(288),
				height: px(36),
				text: 'Label',
				textStyle: {
					fontFamily: 'Arial',
					fontSize: px(18),
					textWrap: 'none',
					bodyInsetLeft: px(inset),
				},
			},
		]);
		expect(page.spans.find(({ text }) => text === 'Label')?.x).toBeCloseTo(x, 2);
	},
);
