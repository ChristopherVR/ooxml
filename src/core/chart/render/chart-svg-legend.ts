import { n, rect, text, type Rect } from './chart-svg-util';
import type { ChartSeriesView, ChartViewModel } from './chart-view';
import { chartAreaRect, chartTextAttributes } from './chart-svg-appearance';
import {
	chartTextWidth,
	chartFontMetrics,
	fitChartText,
	type ChartSvgOptions,
} from './chart-svg-text-metrics';
import { extentOf } from '../extent';
import { hasManualLayoutFields, resolveManualLayoutRect } from '../manual-layout';
import { chartPointsToPixels } from './chart-appearance';
import { strokeAttributes } from './chart-svg-analysis';
import type { ChartStrokeView } from './chart-view-analysis';
import { chartSeriesMarkerSvg } from './chart-svg-markers';

/** Keep the automatic reservation when a legend is moved; overlay releases it. */
export function chartLegendSvg(
	model: ChartViewModel,
	area: Rect,
	frame: { width: number; height: number },
	options: ChartSvgOptions,
): { plot: Rect; markup: string; foreground: boolean } {
	const automatic: string[] = [];
	const bounds: { box?: Rect } = {};
	const reserved = automaticLegend(model, area, automatic, options, bounds);
	const plot = model.legendOverlay ? area : reserved;
	const box = bounds.box;
	if (!box) return { plot, markup: '', foreground: false };
	const manual = resolveManualLayoutRect(model.legendLayout, frame, {
		x: box.x,
		y: box.y,
		width: box.w,
		height: box.h,
	});
	if (!manual) return { plot, markup: automatic.join(''), foreground: !!model.legendOverlay };
	const entries = legendEntries(model);
	const attrs = chartTextAttributes(model, 'legend');
	const size = attrs.size ?? 10;
	const font = chartFontMetrics(attrs, options);
	const keySize = size / 2;
	const keyGap = size / 4;
	const widths = entries.map(
		(entry) => chartTextWidth(entry.label, attrs, options) + keySize + keyGap,
	);
	const horizontal =
		manual.width > manual.height &&
		widths.reduce((sum, width) => sum + width, 0) + size <= manual.width;
	const rowWidth = horizontal ? manual.width / entries.length : manual.width;
	const rowHeight = horizontal ? manual.height : manual.height / entries.length;
	const horizontalGap = Math.max(
		0,
		(manual.width - widths.reduce((sum, width) => sum + width, 0)) / (entries.length + 1),
	);
	let horizontalX = manual.x + horizontalGap;
	const markup = [
		chartAreaRect(model, 'legend', { x: manual.x, y: manual.y, w: manual.width, h: manual.height }),
	];
	const baselineOffset = font ? (font.ascent - font.descent) / 2 : size * 0.35;
	const widest = extentOf(widths).max;
	entries.forEach((entry, i) => {
		const available = horizontal
			? chartTextWidth(entry.label, attrs, options)
			: Math.max(0, rowWidth - size / 2 - keySize - keyGap);
		const label = fitChartText(entry.label, available, attrs, options);
		const contentWidth = Math.min(horizontal ? (widths[i] ?? 0) : widest, rowWidth - size / 2);
		const x = horizontal
			? horizontalX
			: manual.x + Math.max(size / 4, (rowWidth - contentWidth) / 2);
		const centerY = manual.y + (horizontal ? 0 : i * rowHeight) + rowHeight / 2;
		markup.push(rect(x, centerY - keySize / 2, keySize, keySize, entry.color));
		markup.push(text(x + keySize + keyGap, centerY + baselineOffset, label, attrs));
		if (horizontal) horizontalX += (widths[i] ?? 0) + horizontalGap;
	});
	return {
		plot,
		markup: `<g data-chart-legend-layout="true">${markup.join('')}</g>`,
		foreground: true,
	};
}

interface LegendEntry {
	label: string;
	color: string;
	stroke?: ChartStrokeView;
	series?: ChartSeriesView;
}

const TREND_NAMES = {
	linear: 'Linear',
	exponential: 'Exponential',
	logarithmic: 'Logarithmic',
	power: 'Power',
	polynomial: 'Polynomial',
	movingAvg: 'Moving Average',
} as const;

/** A single-line print legend, measured from the same font as the painted labels. */
function printHorizontalLegend(
	model: ChartViewModel,
	area: Rect,
	entries: readonly LegendEntry[],
	out: string[],
	options: ChartSvgOptions,
	bounds: { box?: Rect },
): boolean {
	const measureText = options.powerpointPrint?.measureText;
	if (
		!['b', 't'].includes(model.legendPosition) ||
		!measureText ||
		hasManualLayoutFields(model.legendLayout)
	)
		return false;
	const attrs = chartTextAttributes(model, 'legend');
	const size = attrs.size ?? 10;
	const key = Math.max(chartPointsToPixels(5.5), size / 2);
	const labelGap = size * 0.23;
	const entryGap = size * 0.83;
	const widths = entries.map(({ label }) =>
		chartTextWidth(label, attrs, { ...options, measureText }),
	);
	const width =
		widths.reduce((total, labelWidth) => total + key + labelGap + labelWidth, 0) +
		entryGap * (entries.length - 1);
	const pad = chartPointsToPixels(2);
	if (width + pad * 2 > area.w) return false;
	let x = area.x + (area.w - width) / 2 + pad;
	// The SVG chart area ends one inset inside the chart frame. Native print
	// places the legend baseline about 12 pt above the physical frame edge.
	const baseline =
		model.legendPosition === 't'
			? area.y + chartPointsToPixels(13.4)
			: area.y + area.h - chartPointsToPixels(6);
	const y = baseline - key - size * 0.04;
	const box = { x: x - pad, y: y - pad, w: width + pad * 2, h: key + pad * 2 };
	bounds.box = box;
	out.push(chartAreaRect(model, 'legend', box));
	entries.forEach(({ color, label, stroke }, index) => {
		out.push(
			stroke
				? `<line x1="${x}" y1="${y + key / 2}" x2="${x + key}" y2="${y + key / 2}" ${strokeAttributes(stroke)}/>`
				: rect(x, y, key, key, color),
		);
		out.push(text(x + key + labelGap, baseline, label, attrs));
		x += key + labelGap + widths[index]! + entryGap;
	});
	return true;
}

function legendEntries(model: ChartViewModel): LegendEntry[] {
	if (model.type === 'pie' || model.type === 'doughnut') {
		const first = model.series[0];
		return model.categories.map((label, i) => ({
			label,
			color: first?.pointColors?.[i] ?? first?.color ?? '#4472C4',
		}));
	}
	if ((model.type === 'treemap' || model.type === 'sunburst') && model.hierarchy) {
		const first = model.series[0];
		return model.hierarchy.branches.map((label, i) => ({
			label,
			color:
				first?.pointColors?.[i % Math.max(1, first.pointColors.length)] ??
				first?.color ??
				'#4472C4',
		}));
	}
	if (model.type === 'waterfall' && model.waterfall)
		return [
			{ label: 'Increase', color: model.waterfall.colors.increase },
			{ label: 'Decrease', color: model.waterfall.colors.decrease },
			{ label: 'Total', color: model.waterfall.colors.total },
		];
	return [...model.series, ...(model.extraGroups ?? []).flatMap((g) => g.series)].map((s) => ({
		label: s.name,
		color: s.color,
		...(model.type === 'scatter' ? { series: s } : {}),
	}));
}

/** Draws the legend and returns the area left for the plot. */
function automaticLegend(
	model: ChartViewModel,
	area: Rect,
	out: string[],
	options: ChartSvgOptions,
	bounds: { box?: Rect },
): Rect {
	const entries = legendEntries(model);
	if (!model.showLegend || entries.length === 0) return area;
	const printEntries = [
		...entries,
		...model.series.flatMap((series) =>
			(series.trendlines ?? []).map(({ name, fit, stroke }) => ({
				label: name ?? `${TREND_NAMES[fit.kind]} (${series.name})`,
				color: stroke.color,
				stroke,
			})),
		),
	];
	const pos = model.legendPosition;
	const attrs = chartTextAttributes(model, 'legend')!;
	const size = attrs.size ?? 10;
	const wordScatter =
		options.wordAxisTitleLayout &&
		model.type === 'scatter' &&
		(pos === 'l' || pos === 'r') &&
		!hasManualLayoutFields(model.legendLayout);
	const rowH = Math.max(16, size * (wordScatter ? 1.875 : 1.4));
	if (printHorizontalLegend(model, area, printEntries, out, options, bounds)) {
		const reserve = rowH + 4;
		return { ...area, y: area.y + (pos === 't' ? reserve : 0), h: area.h - reserve };
	}
	if (pos === 't' || pos === 'b') {
		const widths = entries.map((e) =>
			Math.min(chartTextWidth(e.label, attrs, options) + 20, area.w / 2),
		);
		const total = widths.reduce((a, b) => a + b, 0);
		let x = area.x + Math.max(0, (area.w - total) / 2);
		const y = pos === 't' ? area.y + 4 : area.y + area.h - rowH + 4;
		bounds.box = { x: x - 4, y: y - 4, w: Math.min(total, area.w) + 8, h: rowH + 4 };
		out.push(
			chartAreaRect(model, 'legend', {
				x: x - 4,
				y: y - 4,
				w: Math.min(total, area.w) + 8,
				h: rowH + 4,
			}),
		);
		entries.forEach((e, i) => {
			const w = widths[i] ?? 0;
			out.push(rect(x, y, 8, 8, e.color));
			out.push(text(x + 12, y + 8, fitChartText(e.label, w - 16, attrs, options), attrs));
			x += w;
		});
		return pos === 't'
			? { x: area.x, y: area.y + rowH + 4, w: area.w, h: area.h - rowH - 4 }
			: { x: area.x, y: area.y, w: area.w, h: area.h - rowH - 4 };
	}
	const keyWidth = wordScatter ? chartPointsToPixels(19.2) : 8;
	const labelInset = wordScatter ? keyWidth + size * 0.23 : 12;
	const width = Math.min(
		area.w * 0.35,
		extentOf(entries.map((e) => chartTextWidth(e.label, attrs, options))).max +
			labelInset +
			(wordScatter ? chartPointsToPixels(4.2) : 10),
	);
	if (options.powerpointPrint?.measureText && !hasManualLayoutFields(model.legendLayout)) {
		const metrics = { ...options, measureText: options.powerpointPrint.measureText };
		const key = Math.max(chartPointsToPixels(5.5), size / 2);
		const gap = size * 0.23;
		const step = size * 1.8;
		const widest = Math.max(...entries.map(({ label }) => chartTextWidth(label, attrs, metrics)));
		const height = entries.length * step;
		const x =
			pos === 'l'
				? area.x + chartPointsToPixels(5)
				: area.x + area.w - widest - key - gap - chartPointsToPixels(3);
		const baseline =
			pos === 'tr'
				? area.y + chartPointsToPixels(13.4)
				: area.y + (area.h - height) / 2 + size * 1.25;
		const box = { x, y: baseline - size, w: widest + key + gap, h: height };
		if (box.w < area.w / 2 && height < area.h) {
			bounds.box = box;
			out.push(chartAreaRect(model, 'legend', box));
			entries.forEach(({ label, color }, index) => {
				const y = baseline + index * step;
				out.push(rect(x, y - key - size * 0.04, key, key, color));
				out.push(text(x + key + gap, y, label, attrs));
			});
			return {
				...area,
				x: area.x + (pos === 'l' ? width + 8 : 0),
				w: area.w - width - 8,
			};
		}
	}
	const height = entries.length * rowH;
	const x = pos === 'l' ? area.x + 4 : area.x + area.w - width;
	const y0 = pos === 'tr' ? area.y + 4 : area.y + Math.max(0, (area.h - height) / 2);
	bounds.box = { x: x - 4, y: y0, w: width + 4, h: Math.min(height, area.y + area.h - y0) };
	out.push(
		chartAreaRect(model, 'legend', {
			x: x - 4,
			y: y0,
			w: width + 4,
			h: Math.min(height, area.y + area.h - y0),
		}),
	);
	entries.forEach((e, i) => {
		const y = y0 + i * rowH;
		if (y + rowH > area.y + area.h + 2) return;
		const baseline = y + (wordScatter ? rowH - size / 3 : 11);
		if (wordScatter && e.series) {
			const center = baseline - size * 0.29;
			if (e.series.showLine !== false) {
				const stroke = e.series.stroke ?? { color: e.color, width: 2 };
				out.push(
					`<line x1="${n(x)}" x2="${n(x + keyWidth)}" y1="${n(center)}" y2="${n(center)}" ${strokeAttributes(stroke)}/>`,
				);
			}
			const marker = e.series.marker;
			if (marker)
				out.push(chartSeriesMarkerSvg({ color: e.color, marker }, 0, x + keyWidth / 2, center));
		} else out.push(rect(x, y + 3, 8, 8, e.color));
		out.push(
			text(
				x + labelInset,
				baseline,
				fitChartText(e.label, width - labelInset - 4, attrs, options),
				attrs,
			),
		);
	});
	return pos === 'l'
		? { x: area.x + width + 8, y: area.y, w: area.w - width - 8, h: area.h }
		: { x: area.x, y: area.y, w: area.w - width - 8, h: area.h };
}
