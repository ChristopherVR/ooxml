import { line, rect, text, type Rect } from './chart-svg-util';
import type { ChartViewModel } from './chart-view';
import { chartTextWidth, type ChartSvgOptions } from './chart-svg-text-metrics';
import { extentOf } from '../extent';
import { generateMinorAxisTicks } from '../axis-ticks';
import { niceScale, type AxisScale } from './chart-scale';
import { chartPointsToPixels } from './chart-appearance';
import { calcDrawingCoordinate, calcDrawingFontSize } from '../../drawingml/print-font-size';

export { calcDrawingFontSize as calcChartFontSize };

export const CALC_CHART_MARGIN = 0.02;
export const CSS_PX_PER_HUNDREDTH_MM = 96 / 2540;
export const CALC_CHART_PRINTER_PIXEL = 96 / 720;
export const CALC_AXIS_LABEL_GAP = 100 * CSS_PX_PER_HUNDREDTH_MM;
export const CALC_EXTENDED_VALUE_LABEL_GAP = 250 * CSS_PX_PER_HUNDREDTH_MM;
export const CALC_EXTENDED_AXIS_COLOR = '#8B8B8B';
export const CALC_EXTENDED_AXIS_STROKE = 35 * CSS_PX_PER_HUNDREDTH_MM;

export function calcColumnChart(model: ChartViewModel, options?: ChartSvgOptions): boolean {
	return (
		!!options?.calcPrint &&
		model.type === 'column' &&
		!model.horizontal &&
		!model.extraGroups?.length
	);
}

/** The Calc axis drawing model stores tick anchor coordinates in whole hundredths of a millimeter. */
export function calcChartTickPosition(pixels: number): number {
	return Math.trunc(pixels / CSS_PX_PER_HUNDREDTH_MM) * CSS_PX_PER_HUNDREDTH_MM;
}

export function calcHorizontalAxisBaseline(bottom: number, fontSize: number): number {
	return (
		calcChartTickPosition(bottom) + calcChartTickPosition(fontSize * 0.92) + CALC_AXIS_LABEL_GAP
	);
}

export function calcChartLayoutFontSize(size: number, titleLayout: boolean): number {
	const screen = Math.round(size);
	// The title's edit-engine layout is carried from the screen grid to the printer.
	return titleLayout
		? Math.floor(screen / CALC_CHART_PRINTER_PIXEL) * CALC_CHART_PRINTER_PIXEL
		: screen;
}

/** Calc lays chart labels out at an integral screen font size before printing them. */
export function calcChartPrintAdvances(
	label: string,
	attrs: NonNullable<Parameters<typeof text>[3]>,
	options: ChartSvgOptions,
	titleLayout = false,
) {
	const size = attrs.size ?? 10;
	const measure = options.measureLegendText
		? { ...options, measureText: options.measureLegendText }
		: options;
	return {
		size: calcDrawingFontSize(size),
		length: chartTextWidth(
			label,
			{ ...attrs, size: calcChartLayoutFontSize(size, titleLayout) },
			measure,
		),
		proportionalPdfAdvances: true,
	};
}

/** The main chart title starts at the diagram margin plus 1.35 mm. */
export function calcChartTitleInset(frameHeight: number): number {
	return frameHeight * CALC_CHART_MARGIN + 135 * CSS_PX_PER_HUNDREDTH_MM - 4;
}

export const calcChartPlaceholder = (type: ChartViewModel['type']): boolean =>
	type === 'waterfall' || type === 'treemap' || type === 'sunburst';

/** The extended chart axes use centered tick marks, including subdivisions of the value scale. */
export function calcExtendedAxisTicks(
	plot: Rect,
	scale: AxisScale,
	value: (value: number) => number,
	zero: number,
	categoryIntervals: number,
): string {
	const majorHalf = 150 * CSS_PX_PER_HUNDREDTH_MM;
	const minorHalf = (majorHalf * 3) / 4;
	const stroke = [CALC_EXTENDED_AXIS_COLOR, CALC_EXTENDED_AXIS_STROKE] as const;
	const marks: string[] = [];
	for (let i = 0; i <= categoryIntervals; i++) {
		const x = plot.x + (i * plot.w) / categoryIntervals;
		marks.push(line(x, zero - majorHalf, x, zero + majorHalf, ...stroke));
		if (i < categoryIntervals) {
			const middle = x + plot.w / (2 * categoryIntervals);
			marks.push(line(middle, zero - minorHalf, middle, zero + minorHalf, ...stroke));
		}
	}
	const valueTick = (t: number, half: number) => {
		const y = value(t);
		return line(plot.x - half, y, plot.x + half, y, ...stroke);
	};
	const minor = generateMinorAxisTicks(
		{ min: scale.min, max: scale.max, span: scale.max - scale.min },
		{ majorUnit: scale.majorUnit, minorUnit: scale.majorUnit / 5 },
	);
	return (
		marks.join('') +
		line(plot.x, plot.y, plot.x, plot.y + plot.h, ...stroke) +
		scale.ticks.map((t) => valueTick(t, majorHalf)).join('') +
		minor.map((t) => valueTick(t, minorHalf)).join('')
	);
}

// The chart drawing device maps the inside of its frame back onto the worksheet.
export function calcChartDrawingScale(width: number, height: number) {
	const frameStroke = 27 * CSS_PX_PER_HUNDREDTH_MM;
	const scale = (extent: number) =>
		Math.max(CSS_PX_PER_HUNDREDTH_MM, extent - frameStroke) / extent;
	return { x: scale(width), y: scale(height) };
}

/** The printer scales a whole-pixel font through the chart's local drawing geometry. */
export function calcChartDeviceText(
	size: number,
	layoutSize: number,
	scale: { x: number; y: number },
	printerAdvances = false,
) {
	const printerHeight =
		Math.round((size * scale.y) / CALC_CHART_PRINTER_PIXEL) * CALC_CHART_PRINTER_PIXEL;
	const advanceHeight = printerHeight / (CSS_PX_PER_HUNDREDTH_MM * scale.y);
	const fontHeight = Math.round(advanceHeight);
	return {
		size: fontHeight * CSS_PX_PER_HUNDREDTH_MM * scale.y,
		precisePosition: true,
		pdfDeviceFontSize: printerAdvances ? advanceHeight : fontHeight,
		pdfLayoutFontSize: layoutSize / CSS_PX_PER_HUNDREDTH_MM,
		pdfWidthScale: scale.x / scale.y,
		pdfPairPlacement: printerAdvances,
	};
}

export function calcChartDeviceLabel(
	label: string,
	attrs: NonNullable<Parameters<typeof text>[3]>,
	options: ChartSvgOptions,
	scale: { x: number; y: number },
	printerAdvances = false,
) {
	const size = attrs.size ?? 10;
	return {
		...calcChartDeviceText(size, Math.round(size), scale, printerAdvances),
		length: calcDrawingCoordinate(calcChartPrintAdvances(label, attrs, options).length) * scale.x,
	};
}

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
	const second = 'of LibreOffice';
	const scale = calcChartDrawingScale(width, height);
	const printAttrs = {
		...attrs,
		...calcChartDeviceText(chartPointsToPixels(10), attrs.size, scale),
	};
	const textWidth = (label: string) =>
		calcChartTickPosition(chartTextWidth(label, attrs, options)) * scale.x;
	const messageWidth = textWidth(first) + 3 * CSS_PX_PER_HUNDREDTH_MM;
	const center = calcChartTickPosition(width / 2);
	const firstBaseline = calcChartTickPosition(height / 2 - 3);
	return (
		rect(center - messageWidth / 2, height / 2 - 15, messageWidth, 30, '#FFFFFF') +
		text(center, firstBaseline, first, { ...printAttrs, length: messageWidth }) +
		text(center, firstBaseline + 397 * CSS_PX_PER_HUNDREDTH_MM * scale.y, second, {
			...printAttrs,
			length: textWidth(second) + 2 * CSS_PX_PER_HUNDREDTH_MM,
		})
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
