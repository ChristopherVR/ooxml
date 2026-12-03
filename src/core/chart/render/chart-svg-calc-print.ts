import { rect, text } from './chart-svg-util';
import type { ChartViewModel } from './chart-view';
import { chartTextWidth, type ChartSvgOptions } from './chart-svg-text-metrics';
import { extentOf } from '../extent';
import { niceScale } from './chart-scale';

export const CALC_CHART_MARGIN = 0.02;
const CSS_PX_PER_HUNDREDTH_MM = 96 / 2540;

export function calcColumnChart(model: ChartViewModel, options?: ChartSvgOptions): boolean {
	return (
		!!options?.calcPrint &&
		model.type === 'column' &&
		!model.horizontal &&
		!model.extraGroups?.length
	);
}

/** Calc stores chart font heights in hundredths of a millimeter. */
export function calcChartFontSize(pixels: number): number {
	const height = Math.round(pixels / CSS_PX_PER_HUNDREDTH_MM) * CSS_PX_PER_HUNDREDTH_MM;
	const hundredthsOfPoint = (72 / 96) * 100;
	return Math.floor(height * hundredthsOfPoint) / hundredthsOfPoint;
}

/** The Calc axis drawing model stores tick anchor coordinates in whole hundredths of a millimeter. */
export function calcChartTickPosition(pixels: number): number {
	return Math.trunc(pixels / CSS_PX_PER_HUNDREDTH_MM) * CSS_PX_PER_HUNDREDTH_MM;
}

/** The main chart title starts at the diagram margin plus 1.35 mm. */
export function calcChartTitleInset(frameHeight: number): number {
	return frameHeight * CALC_CHART_MARGIN + 135 * CSS_PX_PER_HUNDREDTH_MM - 4;
}

export const calcChartPlaceholder = (type: ChartViewModel['type']): boolean =>
	type === 'waterfall' || type === 'treemap' || type === 'sunburst';

export function calcChartPlaceholderSvg(
	width: number,
	height: number,
	options: ChartSvgOptions,
): string {
	const attrs = {
		anchor: 'middle',
		family: 'Liberation Serif, Times New Roman, serif',
		size: 13,
		fill: '#000000',
	} as const;
	const first = 'One or more chart types are unsupported in this version';
	const messageWidth = chartTextWidth(first, attrs, options);
	return (
		rect((width - messageWidth) / 2, height / 2 - 15, messageWidth, 30, '#FFFFFF') +
		text(width / 2, height / 2 - 3, first, attrs) +
		text(width / 2, height / 2 + 12, 'of LibreOffice', attrs)
	);
}

/** Calc keeps the source-series axes visible around an unsupported waterfall. */
export function calcWaterfallAxes(model: ChartViewModel): ChartViewModel {
	const axis = model.axes?.value?.source;
	if (
		axis?.scaling.min !== undefined ||
		axis?.scaling.max !== undefined ||
		axis?.majorUnit !== undefined
	)
		return model;
	const values = model.series.flatMap(({ values }) =>
		values.filter((value): value is number => value !== null),
	);
	if (!values.length) return model;
	const { min, max } = extentOf(values);
	return { ...model, valueAxis: { ...niceScale(min, max), percent: false } };
}
