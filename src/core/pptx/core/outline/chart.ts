/**
 * Native charts for outline slides: theme colours, number formats, and only the furniture the data
 * needs. Few enough points carry their values and need no value axis or gridlines; one series
 * needs no legend and is named above the plot.
 *
 * @module outline/chart
 */
import type { OutlineChart } from '../../../automation/outline-slide';
import type { ChartInput } from '../builders/sdk/types';
import type { SlideBuilder } from '../builders/sdk/SlideBuilder';
import { resolveThemeColorRef } from '../color/theme-color-ref';
import type { ChartPptxElement } from '../types';
import type { PptxThemeColorRef } from '../types/color-ref';
import { chartAltText, chartNumberFormat } from './chart-text';
import { ink } from './deck-decor';
import type { DeckDesign, Frame } from './deck-design-types';
import { textWidth } from './fit';

const ACCENTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const;
/** Values are written on the marks up to this many points. */
const LABELLED_POINTS = 10;

/** Every part off. PowerPoint reads a part that is left out as switched on. */
const NO_LABELS = {
	showValue: false,
	showCategory: false,
	showSeriesName: false,
	showPercent: false,
	showLegendKey: false,
};

/** Room right of the plot for the names of lines, px. */
const END_NAMES = 136;

/** The hex a theme colour has in `design`. */
export function designColor(design: DeckDesign, ref: PptxThemeColorRef): string {
	const { dk1, lt1, dk2, lt2 } = design.colors;
	const map = design.dark
		? { bg1: dk1, tx1: lt1, bg2: dk2, tx2: lt2 }
		: { bg1: lt1, tx1: dk1, bg2: lt2, tx2: dk2 };
	return resolveThemeColorRef(ref, { ...design.colors, ...map })!;
}

/** Whether category names are too wide to stand under columns on one line. */
function needsBars({ categories }: OutlineChart, width: number): boolean {
	const slot = (width - 40) / categories.length;
	return categories.length <= 12 && categories.some((name) => textWidth(name, 14) > slot * 0.95);
}

function chartInput(chart: OutlineChart, design: DeckDesign, frame: Frame) {
	const themeColors: Record<string, PptxThemeColorRef> = {};
	const color = (ref: PptxThemeColorRef) => {
		const hex = designColor(design, ref);
		themeColors[hex] = ref;
		return hex;
	};
	const { type, categories, series, stacked, highlight } = chart;
	const round = type === 'pie' || type === 'doughnut';
	const lines = type === 'line';
	const single = series.length === 1;
	const bars = type === 'bar' || (type === 'column' && needsBars(chart, frame.width));
	const text = color(ink('tx1'));
	const paper = color(ink('bg1'));
	const muted = color(design.muted);
	const rule = color(design.rule);
	const quiet = highlight === undefined ? '' : color(design.quiet);
	const accents = ACCENTS.map((scheme) => color(ink(scheme)));
	const format = chartNumberFormat(chart);
	const points = categories.length * series.length;
	const drawn = single ? categories.length : points;
	const tone = (name: string, i: number) =>
		highlight === undefined
			? accents[i % accents.length]!
			: name === highlight
				? accents[0]!
				: quiet;
	// With one series picked out, its values are the ones to read. A picked line says its last one.
	const picked = !single && highlight !== undefined;
	const labelled =
		type !== 'area' &&
		!(picked && lines) &&
		(picked ? categories.length : drawn) <= LABELLED_POINTS;
	const label = {
		showValue: true,
		numberFormat: format,
		font: { size: 14, bold: true, color: stacked ? paper : text },
		position: stacked ? ('ctr' as const) : lines ? ('t' as const) : ('outEnd' as const),
	};
	const titleFont = { size: 14, bold: false, color: muted, family: '+mn-lt' };
	const base = {
		categories: [...categories],
		embedWorkbook: true,
		themeColors,
		legendFont: { size: 14, color: text },
	} satisfies Partial<ChartInput>;

	if (round) {
		const shares =
			chart.format === undefined || chart.format === 'percent' || chart.format === 'fraction';
		const font = {
			size: type === 'pie' ? 16 : 14,
			bold: type !== 'pie',
			color: type === 'pie' ? text : paper,
		};
		return {
			...base,
			series: [
				{
					name: series[0]!.name,
					values: [...series[0]!.values],
					pointColors: categories.map(tone),
				},
			],
			hasLegend: type === 'doughnut',
			legendPosition: 'r',
			legendFont: { size: 16, color: text },
			...(type === 'doughnut' && { holeSize: 58 }),
			dataLabels: {
				...(shares ? { showPercent: true } : { showValue: true }),
				numberFormat: shares ? '0%' : format,
				...(type === 'pie' && { showCategory: true, position: 'outEnd' as const }),
				font,
			},
			title: series[0]!.name,
			titleFont,
		} satisfies ChartInput;
	}
	const negative = series.some((s) => s.values.some((value) => value < 0));
	const values = !labelled || (picked && !stacked);
	const colorOf = (name: string, i: number) =>
		!single || highlight === undefined ? tone(name, i) : lines ? accents[0]! : quiet;
	return {
		...base,
		series: series.map(({ name, values: data }, i) => ({
			name,
			values: [...data],
			color: colorOf(name, i),
			...(single &&
				highlight !== undefined &&
				type !== 'area' &&
				!lines && {
					pointColors: categories.map(tone),
				}),
			...(lines && {
				line: { width: picked && name !== highlight ? 2 : 3 },
				marker: {
					symbol: 'circle' as const,
					size: categories.length > 12 ? 5 : 8,
					// Left out, PowerPoint gives markers the series' own accent.
					fill: colorOf(name, i),
					line: { color: colorOf(name, i) },
				},
			}),
			...(picked && labelled && name === highlight
				? { dataLabels: label }
				: namedAtEnds(chart) && !labelled && { dataLabels: NO_LABELS }),
		})),
		...(!lines &&
			type !== 'area' && {
				barDirection: bars ? ('bar' as const) : ('col' as const),
				gapWidth: single || stacked ? 60 : 70,
				...(!stacked && !single && { overlap: -6 }),
			}),
		grouping: stacked ? 'stacked' : 'clustered',
		...(labelled && !picked && { dataLabels: label }),
		hasLegend: !single && !namedAtEnds(chart),
		legendPosition: 't',
		...(single && { title: series[0]!.name, titleFont }),
		axes: {
			catAx: {
				font: { size: categories.length > 12 ? 12 : 14, color: text },
				line: { color: rule, width: 1 },
				majorTickMark: 'none',
				minorTickMark: 'none',
				...(bars && { orientation: 'maxMin' as const }),
				// Names stay clear of bars that point the other way.
				...(negative && { tickLabelPosition: 'low' as const }),
			},
			valAx: {
				font: { size: 12, color: muted },
				numberFormat: format,
				line: 'none',
				majorTickMark: 'none',
				minorTickMark: 'none',
				...(values
					? { majorGridlinesLine: { color: rule, width: 0.75 } }
					: { visible: false, majorGridlines: false }),
				...(bars && values && { crosses: 'max' as const }),
				...(!lines && !negative && { min: 0 }),
			},
		},
	} satisfies ChartInput;
}

/**
 * Whether each line can carry its name at its last point: few lines, ending far enough apart for
 * one line of text each. Names beside the lines are read faster than a legend.
 */
export function namedAtEnds({ type, series }: OutlineChart): boolean {
	if (type !== 'line' || series.length < 2 || series.length > 4) return false;
	if (series.some(({ name }) => textWidth(name, 14, true) > END_NAMES - 16)) return false;
	const values = series.flatMap((s) => [...s.values]);
	const range = Math.max(...values) - Math.min(0, ...values);
	const ends = series.map((s) => s.values.at(-1)!).sort((a, b) => a - b);
	return ends.every((end, i) => !i || end - ends[i - 1]! > range * 0.08);
}

/** A share of the chart's box, as manual layouts want it. */
const share = (px: number, of: number) => Math.round((px / of) * 1000) / 1000;
const edgeBox = (box: Frame, frame: Frame) => ({
	xMode: 'edge' as const,
	yMode: 'edge' as const,
	x: share(box.x, frame.width),
	y: share(box.y, frame.height),
	width: share(box.width, frame.width),
	height: share(box.height, frame.height),
});

/** Names each line at its last point, with the value there when its values are to be read. */
function nameLines(
	element: ChartPptxElement,
	{ highlight, ...chart }: OutlineChart,
	colors: readonly string[],
): void {
	const numberFormat = chartNumberFormat(chart);
	for (const [i, series] of element.chartData!.series.entries())
		series.dataLabels = [
			{
				idx: series.values.length - 1,
				showSerName: true,
				showVal: series.name === highlight || !!series.dataLabelOptions?.showValue,
				showCatName: false,
				showPercent: false,
				showLegendKey: false,
				showBubbleSize: false,
				separator: ' ',
				position: 'r',
				numberFormat,
				txPr: { fontSize: 14, bold: true, color: colors[i]! },
			},
		];
}

/** Where the plot goes when the automatic place wastes room or cuts labels off. */
function chartLayouts(chart: OutlineChart, frame: Frame, titled: boolean) {
	const top = titled ? 48 : 16;
	const inner = (box: Frame) => ({ layoutTarget: 'inner' as const, ...edgeBox(box, frame) });
	const height = frame.height - top - 48;
	if (namedAtEnds(chart))
		return {
			plotArea: inner({ x: 64, y: top, width: frame.width - 64 - END_NAMES, height }),
		};
	if (chart.type === 'area' && chart.series.length === 1)
		return { plotArea: inner({ x: 64, y: top, width: frame.width - 104, height }) };
	if (chart.type === 'pie') {
		const size = frame.height - 144;
		const x = (frame.width - size) / 2;
		return { plotArea: inner({ x, y: 88, width: size, height: size }) };
	}
	if (chart.type !== 'doughnut') return {};
	const size = frame.height - 64;
	const names = Math.min(
		260,
		40 + Math.max(...chart.categories.map((name) => textWidth(name, 16))),
	);
	const x = (frame.width - size - 40 - names) / 2;
	const lines = chart.categories.length * 32;
	return {
		plotArea: inner({ x, y: 48, width: size, height: size }),
		legend: edgeBox(
			{ x: x + size + 40, y: 48 + (size - lines) / 2, width: names, height: lines },
			frame,
		),
	};
}

export function addOutlineChart(
	builder: SlideBuilder,
	chart: OutlineChart,
	design: DeckDesign,
	frame: Frame,
	title: string,
): void {
	const input = chartInput(chart, design, frame);
	builder.addChart(chart.type === 'column' ? 'bar' : chart.type, input, frame);
	const element = builder.build().elements.at(-1) as ChartPptxElement;
	element.altText = chartAltText(chart, title);
	element.placeholderXml = { '@_idx': '1' };
	if (namedAtEnds(chart))
		nameLines(
			element,
			chart,
			chart.series.map(({ name }) =>
				designColor(
					design,
					chart.highlight === undefined || name === chart.highlight ? ink('tx1') : design.muted,
				),
			),
		);
	const titled = 'title' in input && input.title !== undefined;
	element.chartData!.layouts = {
		...(titled && { title: { xMode: 'edge', yMode: 'edge', x: 0, y: 0 } }),
		...chartLayouts(chart, frame, titled),
	};
}
