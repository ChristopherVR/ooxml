import { chartTableMetrics } from './chart-svg-data-table';
import { chartDateAxis } from './chart-svg-date-axis';
import { chartLineSvg } from './chart-svg-line';
import { chartPlotRect, wordColumnPlot } from './chart-svg-plot-layout';
import { hasManualLayoutFields, type ChartFrameSize } from '../manual-layout';
import { chartMarkerRadius, chartSeriesMarkerSvg } from './chart-svg-markers';
import { axisTickText, axisGridlines, axisLine } from './chart-svg-axes';
import { chartAxisRatio, chartAxisLabels } from './chart-view-axes';
import { fit, n, text, textWidth, type Rect } from './chart-svg-util';
import { extentOf } from '../extent';
import { categoryTotals, type ChartViewModel } from './chart-view';
import { chartAreaRect, chartTextAttributes } from './chart-svg-appearance';
import {
	chartFontMetrics,
	chartTextWidth,
	fitChartText,
	type ChartSvgOptions,
} from './chart-svg-text-metrics';
import { powerpointPrintPlot } from './chart-svg-powerpoint-print';
import { pointLabels, type PointMark } from './chart-svg-labels';

export interface Frame {
	order?: number[];
	plot: Rect;
	/** Value to pixel along the value axis. */
	value: (v: number) => number;
	/** Category index to the centre of its band along the category axis. */
	band: (i: number) => number;
	bandSize: number;
	powerpointPrint?: boolean;
	/** Value to pixel along the secondary value axis of a combination chart. */
	secondary?: (v: number) => number;
}

/** Axes, gridlines and labels; returns the plot frame for the series painters. */
export function cartesianAxes(
	model: ChartViewModel,
	area: Rect,
	out: string[],
	size?: ChartFrameSize,
	options?: ChartSvgOptions,
	categoryTitleReserve?: number,
): Frame | undefined {
	const scale = model.valueAxis;
	if (!scale) return undefined;
	const table = chartTableMetrics(model);
	if (table)
		area = {
			...area,
			x: Math.max(area.x, table.keyW + 8),
			w: Math.max(1, area.w - Math.max(0, table.keyW + 8 - area.x)),
			h: Math.max(1, area.h - table.height),
		};
	const labels = scale.ticks.map((t) => axisTickText(t, model.axes?.value, scale.percent));
	const valueAttrs = chartTextAttributes(model, 'valueAxis')!;
	const categoryAttrs = chartTextAttributes(model, 'categoryAxis')!;
	const valueSize = valueAttrs.size ?? 10;
	const categorySize = categoryAttrs.size ?? 10;
	const valueLabels =
		chartAxisLabels(model.axes?.value) && model.appearance?.valueAxis?.labelsVisible !== false;
	const categoryLabels =
		!table &&
		chartAxisLabels(model.axes?.category) &&
		model.appearance?.categoryAxis?.labelsVisible !== false;
	const labelW = valueLabels ? Math.max(...labels.map((l) => textWidth(l, valueSize)), 8) + 6 : 4;
	const horizontal = model.horizontal;
	const cats = Math.max(1, model.categories.length);
	const catW = Math.min(
		area.w * 0.3,
		Math.max(extentOf(model.categories.map((c) => textWidth(c, categorySize))).max, 8) + 6,
	);
	const second = horizontal ? undefined : model.secondaryAxis;
	const secondLabels =
		second?.ticks.map((t) => axisTickText(t, model.axes?.secondary, second.percent)) ?? [];
	const secondW = second
		? valueLabels
			? Math.max(...secondLabels.map((l) => textWidth(l, valueSize)), 8) + 8
			: 4
		: 0;
	const auto: Rect = horizontal
		? {
				x: area.x + catW,
				y: area.y,
				w: Math.max(1, area.w - catW - 4),
				h: Math.max(1, area.h - Math.max(16, valueSize * 1.5)),
			}
		: {
				x: area.x + labelW,
				y: area.y + 4,
				w: Math.max(1, area.w - labelW - 4 - secondW),
				h: Math.max(1, area.h - Math.max(20, categorySize * 1.5)),
			};
	const printOptions = options?.powerpointPrint && {
		...options,
		...(options.powerpointPrint.measureText && {
			measureText: options.powerpointPrint.measureText,
		}),
	};
	const crossesOnCategory =
		!horizontal &&
		cats > 1 &&
		model.axes?.category?.source.kind !== 'date' &&
		(model.type === 'line' || model.type === 'area') &&
		(model.axes?.value?.source.crossBetween === 'midCat' ||
			(!!printOptions && model.type === 'area' && !model.axes?.value?.source.crossBetween));
	const reverseCategories = model.axes?.category?.range.reverseOrder;
	const rightCategory = model.categories[reverseCategories ? 0 : cats - 1] ?? '';
	const printPlot =
		printOptions &&
		size &&
		powerpointPrintPlot(model, {
			frame: size,
			top: area.y,
			valueFontSize: valueSize,
			categoryFontSize: categorySize,
			valueLabelWidth: valueLabels
				? Math.max(0, ...labels.map((label) => chartTextWidth(label, valueAttrs, printOptions)))
				: undefined,
			categoryLabels,
			legendLabelWidth: Math.max(
				0,
				...model.series.map(({ name }) =>
					chartTextWidth(name, chartTextAttributes(model, 'legend'), printOptions),
				),
			),
			rightCategoryHalfWidth:
				crossesOnCategory && categoryLabels
					? chartTextWidth(rightCategory, categoryAttrs, printOptions) / 2
					: 0,
		});
	const wordPlot = wordColumnPlot(
		model,
		size,
		options,
		valueLabels ? labels : undefined,
		categoryLabels,
		categoryTitleReserve,
	);
	const initialPlot = printPlot || wordPlot?.plot || chartPlotRect(model, auto, area, size);
	const dateMarkup: string[] = [];
	const dateLabelBounds =
		categoryLabels && !printPlot && !hasManualLayoutFields(model.plotLayout) ? area : undefined;
	const measureWordDatePlot =
		options?.wordAxisTitleLayout && model.axes?.category?.source.kind === 'date' && dateLabelBounds;
	const wordValueFont =
		measureWordDatePlot && valueLabels ? chartFontMetrics(valueAttrs, options) : undefined;
	const wordValueLabels =
		measureWordDatePlot && valueLabels
			? {
					width: Math.max(0, ...labels.map((label) => chartTextWidth(label, valueAttrs, options))),
					size: valueSize,
					lineHeight: wordValueFont
						? wordValueFont.ascent + wordValueFont.descent
						: 1.22 * valueSize,
				}
			: undefined;
	const dates = chartDateAxis(
		model,
		initialPlot,
		dateMarkup,
		dateLabelBounds,
		options,
		wordValueLabels,
	);
	const plot = dates?.plot ?? initialPlot;
	const value = horizontal
		? (v: number): number => plot.x + chartAxisRatio(v, scale, model.axes?.value) * plot.w
		: (v: number): number => plot.y + plot.h - chartAxisRatio(v, scale, model.axes?.value) * plot.h;
	const bandSize =
		dates?.bandSize ?? (horizontal ? plot.h : plot.w) / (crossesOnCategory ? cats - 1 : cats);
	const index = (i: number): number => (reverseCategories ? cats - 1 - i : i);
	const band =
		dates?.band ??
		(horizontal
			? (i: number): number => plot.y + plot.h - bandSize * (index(i) + 0.5) // first category at the bottom, as Excel
			: (i: number): number => plot.x + bandSize * (index(i) + (crossesOnCategory ? 0 : 0.5)));
	out.push(chartAreaRect(model, 'plotArea', plot));
	out.push(axisGridlines(model, model.axes?.value, scale.ticks, value, plot, horizontal));
	if (model.axes?.category?.source.majorGridlines || model.axes?.category?.source.minorGridlines)
		out.push(
			axisGridlines(
				model,
				model.axes.category,
				model.categories.map((_, i) => i),
				band,
				plot,
				!horizontal,
			),
		);

	const wordValueLabelGap = dates?.wordValueLabelGap ?? wordPlot?.valueLabelGap;
	const valueLabelGap = wordValueLabelGap ?? (printPlot ? valueSize * 0.92 : 4);
	const valueLabelBaseline = valueSize * (wordValueLabelGap === undefined ? 0.3 : 0.28);
	scale.ticks.forEach((t, i) => {
		const p = value(t);
		const label = labels[i] ?? '';
		if (horizontal) {
			if (valueLabels)
				out.push(
					text(p, plot.y + plot.h + valueSize + 2, label, { anchor: 'middle', ...valueAttrs }),
				);
		} else {
			if (valueLabels)
				out.push(
					text(plot.x - valueLabelGap, p + valueLabelBaseline, label, {
						anchor: 'end',
						...valueAttrs,
					}),
				);
		}
	});
	const source = model.axes?.value?.source;
	const crossing =
		source?.crosses === 'max'
			? scale.max
			: source?.crosses === 'min'
				? scale.min
				: (source?.crossesAt ?? 0);
	const zero = value(Math.min(Math.max(crossing, scale.min), scale.max));
	if (horizontal)
		out.push(
			axisLine(model, model.axes?.category, 'categoryAxis', zero, plot.y, zero, plot.y + plot.h),
		);
	else
		out.push(
			axisLine(model, model.axes?.category, 'categoryAxis', plot.x, zero, plot.x + plot.w, zero),
		);
	out.push(...dateMarkup);
	const step = Math.max(
		1,
		Math.ceil(cats / Math.max(1, Math.floor((horizontal ? plot.h : plot.w) / 14))),
	);
	model.categories.forEach((c, i) => {
		if (dates || !categoryLabels || i % step !== 0) return;
		const p = band(i);
		if (horizontal)
			out.push(
				text(plot.x - 4, p + categorySize * 0.3, fit(c, catW - 6, categorySize), {
					anchor: 'end',
					...categoryAttrs,
				}),
			);
		else
			out.push(
				text(
					p,
					plot.y +
						plot.h +
						(wordPlot?.categoryLabelBaseline ??
							(printPlot ? categorySize * 1.58 : categorySize + 3)),
					printPlot && printOptions
						? fitChartText(c, bandSize * step, categoryAttrs, printOptions)
						: fit(c, bandSize * step, categorySize),
					{ anchor: 'middle', ...categoryAttrs },
				),
			);
	});
	const frame: Frame = {
		plot,
		value,
		band,
		bandSize,
		...(printOptions ? { powerpointPrint: true } : {}),
		...(dates ? { order: dates.order } : {}),
	};
	if (second) {
		frame.secondary = (v) =>
			plot.y + plot.h - chartAxisRatio(v, second, model.axes?.secondary) * plot.h;
		out.push(
			axisLine(
				model,
				model.axes?.secondary,
				'valueAxis',
				plot.x + plot.w,
				plot.y,
				plot.x + plot.w,
				plot.y + plot.h,
			),
		);
		if (
			model.axes?.secondary?.source.majorGridlines ||
			model.axes?.secondary?.source.minorGridlines
		)
			out.push(
				axisGridlines(model, model.axes.secondary, second.ticks, frame.secondary, plot, false),
			);
		if (chartAxisLabels(model.axes?.secondary))
			second.ticks.forEach((t, i) =>
				out.push(
					text(plot.x + plot.w + 4, frame.secondary!(t) + valueSize * 0.3, secondLabels[i] ?? '', {
						anchor: 'start',
						...valueAttrs,
					}),
				),
			);
	}
	return frame;
}

/** Values to plot per series, after percent-stacking. */
export function plotted(model: ChartViewModel): (number | null)[][] {
	if (model.grouping !== 'percentStacked') return model.series.map((s) => s.values);
	const totals = categoryTotals(model);
	return model.series.map((s) =>
		s.values.map((v, i) => (v === null ? null : v / (totals[i] || 1))),
	);
}

export function linesAndAreas(model: ChartViewModel, frame: Frame, out: string[]): void {
	const values = plotted(model);
	const stacked = model.grouping === 'stacked' || model.grouping === 'percentStacked';
	const acc = new Array<number>(model.categories.length).fill(0);
	const area = model.type === 'area';
	const marks: PointMark[] = [];
	const layers: {
		points: [number, number][];
		lower: [number, number][];
		color: string;
		filter: string;
		series: ChartViewModel['series'][number];
	}[] = [];
	model.series.forEach((s, si) => {
		const points: [number, number][] = [];
		const lower: [number, number][] = [];
		(frame.order ?? model.categories.map((_, i) => i)).forEach((i) => {
			const v = values[si]?.[i] ?? null;
			if (v === null && !area) {
				points.push([NaN, NaN]);
				return;
			}
			const below = stacked ? (acc[i] ?? 0) : 0;
			const top = below + (v ?? 0);
			if (stacked) acc[i] = top;
			const x = frame.band(i);
			const topY = frame.value(top);
			const bottomY = frame.value(below);
			points.push([x, topY]);
			marks.push({
				series: s,
				index: i,
				x,
				y: area ? (topY + bottomY) / 2 : topY,
				radius: area ? 0 : chartMarkerRadius(s, i, 2.5),
			});
			lower.push([x, bottomY]);
		});
		layers.push({
			series: s,
			points,
			lower,
			color: s.color,
			filter: s.shadowFilter ? ` filter="${s.shadowFilter}"` : '',
		});
	});
	// PowerPoint's PDF paints ordinary area series opaque in chart order.
	const paintOrder = area && !frame.powerpointPrint ? [...layers].reverse() : layers;
	for (const { points, lower, color, filter, series } of paintOrder) {
		if (area) {
			const poly = [...points, ...[...lower].reverse()]
				.map(([x, y]) => `${n(x)},${n(y)}`)
				.join(' ');
			out.push(`<polygon points="${poly}" fill="${color}"${filter}/>`);
			continue;
		}
		let segment: { x: number; y: number }[] = [];
		const flush = (): void => {
			out.push(chartLineSvg(segment, series));
			segment = [];
		};
		for (const [x, y] of points) {
			if (Number.isNaN(x)) flush();
			else segment.push({ x, y });
		}
		flush();
		points.forEach(([x, y], index) => {
			if (!Number.isNaN(x))
				out.push(chartSeriesMarkerSvg(series, frame.order?.[index] ?? index, x, y, 2.5));
		});
	}
	pointLabels(model, marks, out);
}
