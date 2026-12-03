/**
 * chart-horizontal-bars-helpers.ts: geometry/fill helpers for the transposed
 * (horizontal) bar-chart builder, split out of `chart-horizontal-bars.ts` to
 * keep that file within the repo's ~300-LOC limit.
 *
 * @module chart-horizontal-bars-helpers
 */
import type { PptxChartAxisFormatting, PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';

import { buildVerticalStyledGridline } from './chart-axis-primitives';
import { isNoLine } from './chart-axis-style';
import { resolveDataPointFill, resolveVaryColorFill } from './chart-datapoint-style';
import { DEFAULT_CHART_TEXT_PX } from './chart-font';
import type { PlotLayout, SvgLine, SvgText, ValueRange } from './chart-view-model';
import {
	AXIS_LABEL_COLOR,
	axisTickValues,
	formatAxisValue,
	GRIDLINE_COLOR,
	paletteColor,
	seriesColor,
} from './chart-view-model';
import { estimateTextWidth } from './text-wrap-estimate';

/** Map a value onto the horizontal (x) axis: min at the left, max at the right. */
export function valueToX(val: number, range: ValueRange, leftX: number, rightX: number): number {
	const usable = rightX - leftX;
	let ratio: number;
	if (range.logScale && range.logBase) {
		const base = range.logBase,
			clampedVal = Math.max(val, range.min),
			logVal = Math.log(clampedVal) / Math.log(base),
			logMin = Math.log(range.min) / Math.log(base);
		ratio = (logVal - logMin) / range.span;
	} else {
		ratio = (val - range.min) / range.span;
	}
	return range.reverseOrder ? rightX - ratio * usable : leftX + ratio * usable;
}

/**
 * Vertical value gridlines + tick labels below the plot, or above it when `labelsAtTop`
 * (the transposed value axis).
 * `showMajorGridlines` comes from `shouldRenderMajorGridlines`, as on the
 * column engine; gridlines take their line from `c:majorGridlines/c:spPr`.
 */
export function buildTransposedValueAxis(
	range: ValueRange,
	layout: PlotLayout,
	axis?: PptxChartAxisFormatting,
	showMajorGridlines = true,
	labelsAtTop = false,
): { gridlines: SvgLine[]; axisLabels: SvgText[] } {
	const gridlines: SvgLine[] = [],
		axisLabels: SvgText[] = [],
		drawGridlines = showMajorGridlines && !isNoLine(axis?.majorGridlinesSpPr);
	for (const val of axisTickValues(range)) {
		const x = valueToX(val, range, layout.plotLeft, layout.plotRight);
		if (drawGridlines) {
			gridlines.push(
				buildVerticalStyledGridline(
					x,
					layout,
					axis?.majorGridlinesSpPr,
					GRIDLINE_COLOR,
					1,
					undefined,
					undefined,
				),
			);
		}
		axisLabels.push({
			kind: 'text',
			x,
			y: labelsAtTop ? layout.plotTop - 6 : layout.plotBottom + 12,
			text: formatAxisValue(val),
			fontSize: DEFAULT_CHART_TEXT_PX,
			fill: AXIS_LABEL_COLOR,
			textAnchor: 'middle',
		});
	}
	return { gridlines, axisLabels };
}

/** Left-anchored category labels, one per band, centred on the band; the first at the bottom unless `reversed`. */
export function buildSideCategoryLabels(
	categoryLabels: ReadonlyArray<string>,
	layout: PlotLayout,
	reversed = false,
): SvgText[] {
	const catCount = Math.max(categoryLabels.length, 1),
		band = layout.plotHeight / catCount;
	return categoryLabels.map((label, i) => ({
		kind: 'text' as const,
		x: layout.plotLeft - 4,
		y: reversed ? layout.plotTop + band * (i + 0.5) : layout.plotBottom - band * (i + 0.5),
		text: label,
		fontSize: DEFAULT_CHART_TEXT_PX,
		fill: AXIS_LABEL_COLOR,
		textAnchor: 'end' as const,
		dominantBaseline: 'central',
	}));
}

/**
 * Width, in px, of the widest category label at the given font size: how
 * much horizontal space a horizontal-bar chart's LEFT axis band must reserve
 * so its category text does not clip against the chart's own left edge (see
 * `leftAxisBand` in chart-view-model-layout.ts, which turns this into the
 * actual plot-area inset). Returns 0 for no labels, which leaves the default
 * numeric-axis inset unchanged.
 */
export function widestCategoryLabelWidth(
	categoryLabels: ReadonlyArray<string>,
	fontSize: number,
): number {
	return categoryLabels.reduce(
		(max, label) => Math.max(max, estimateTextWidth(label, fontSize)),
		0,
	);
}

/** Per-category absolute totals (for percentStacked normalisation). */
export function categoryTotals(series: ReadonlyArray<PptxChartSeries>, catCount: number): number[] {
	return Array.from({ length: catCount }, (_, ci) =>
		series.reduce((sum, s) => sum + Math.abs(s.values[ci] ?? 0), 0),
	);
}

/** Resolve the fill for one bar, honouring dPt overrides and varyColors. */
export function barFill(
	chartData: PptxChartData,
	series: PptxChartSeries,
	seriesIndex: number,
	pointIndex: number,
): string {
	const palette = chartData.colorPalette;
	if (chartData.varyColors === true && chartData.series.length === 1) {
		return resolveVaryColorFill(series, pointIndex, paletteColor(pointIndex, palette));
	}
	return (
		resolveDataPointFill(series, pointIndex, paletteColor(seriesIndex, palette)) ??
		seriesColor(series, seriesIndex, palette)
	);
}
