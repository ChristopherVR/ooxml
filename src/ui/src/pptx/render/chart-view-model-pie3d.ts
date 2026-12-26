/**
 * chart-view-model-pie3d.ts: PowerPoint's 3-D pie (`c:pie3DChart`) on the
 * slide, laid out by the chart painter's shared geometry
 * (`ooxml-core/chart`'s `chart3DPie*`): the plot area's manual layout or
 * Office's automatic plot, the tilted disc and its side wall, exploded slices
 * painted back-to-front, and outside labels set off from the rim with
 * Office's bent leader lines. PowerPoint 16's slide export of issue #884's
 * charts matches Word's within 1 pt, so both products share one layout.
 *
 * The view box is the chart frame itself (not the flat pie's square), so a
 * wide 3-D pie and its labels use the whole frame.
 *
 * @module chart-view-model-pie3d
 */
import {
	chart3DPieFitArea,
	chart3DPieGeometry,
	chart3DPieInsideLabel,
	chart3DPieLabelOutside,
	chart3DPieLeader,
	chart3DPieOutsideLabel,
	chart3DPiePaintOrder,
	chart3DPieSlices,
	shadeChart3DFace,
	type Chart3DPieGeometry,
	type Chart3DPieSlice,
} from 'ooxml-core/chart';
import type { PptxChartData, PptxChartSeries, PptxElement } from 'ooxml-core/pptx';

import { findPointLabel, resolveLabelPosition } from './chart-data-label-anchor';
import { buildDataLabelDecorations } from './chart-data-label-callout';
import { findDataPoint, resolveDataPointExplosion } from './chart-datapoint-style';
import { CHART_PX_PER_PT, DEFAULT_CHART_DATA_LABEL_PX } from './chart-font';
import { DATA_LABEL_LINE_HEIGHT, DATA_LABEL_PAD_X, dataLabelBoxSize } from './chart-label-measure';
import {
	applyLabelManualLayout,
	hasManualLayoutFields,
	manualLayoutOf,
	resolveManualLayoutRect,
} from './chart-manual-layout';
import { labelTextStyle } from './chart-pie-label-helpers';
import { chartTitleReservePx } from './chart-title-band';
import { pieChrome, pieLabelContent } from './chart-view-model-pie';
import { buildMarkTooltip, paletteColor } from './chart-view-model-scale';
import type { ChartViewModel, SvgPrimitive, SvgText } from './chart-view-model-types';

/** The painter's chart-area inset (6 pt), inside which Office's automatic plot sits. */
const CHART_INSET = 8;
/** The legend row the flat pie reserves below the plot. */
const LEGEND_RESERVE = 20;
/** Where a central baseline sits below the middle of its line, in ems. */
const CENTRAL_BASELINE = 0.35;
const DEFAULT_LEADER = '#94a3b8';

/**
 * A slice's fill: the point's own `c:dPt` fill, else the series fill (Office
 * paints every other point of a `varyColors` pie in it), else the palette's.
 */
export function pie3DSliceFill(chartData: PptxChartData, pointIndex: number): string {
	const series = chartData.series[0];
	const vary = chartData.varyColors !== false;
	return (
		(series && findDataPoint(series, pointIndex)?.spPr?.fillColor) ??
		series?.color ??
		paletteColor(vary ? pointIndex : 0, chartData.colorPalette)
	);
}

/** A slice's outline: the point's, else the series', else Office's thin white seam. */
function sliceOutline(
	chartData: PptxChartData,
	series: PptxChartSeries,
	pointIndex: number,
): { stroke: string; strokeWidth: number } {
	const point = series.dataPoints?.find((p) => p.idx === pointIndex)?.spPr;
	if (point?.lineNoFill) {
		return { stroke: 'none', strokeWidth: 0 };
	}
	if (point?.strokeColor) {
		return {
			stroke: point.strokeColor,
			strokeWidth: (point.strokeWidth ?? series.lineWidth ?? 0.75) * CHART_PX_PER_PT,
		};
	}
	if (series.lineNoFill) {
		return { stroke: 'none', strokeWidth: 0 };
	}
	const line = chartData.elementFormats?.['series:0']?.line;
	if (line?.kind === 'solid' && line.color) {
		return {
			stroke: line.color,
			strokeWidth: (series.lineWidth ?? line.width ?? 0.75) * CHART_PX_PER_PT,
		};
	}
	return { stroke: '#ffffff', strokeWidth: 1 };
}

/** The pie's plot: the authored inner rectangle, else the chart area less title and legend. */
function pie3DPlot(
	element: PptxElement,
	chartData: PptxChartData,
): { x: number; y: number; w: number; h: number; manual: boolean } {
	const title = chartTitleReservePx(chartData, element.height);
	const legend = chartData.style?.hasLegend ? LEGEND_RESERVE : 0;
	const auto = {
		x: CHART_INSET,
		y: CHART_INSET + title,
		width: Math.max(1, element.width - CHART_INSET * 2),
		height: Math.max(1, element.height - CHART_INSET * 2 - title - legend),
	};
	const manual = resolveManualLayoutRect(
		manualLayoutOf(chartData, 'plotArea'),
		{ width: element.width, height: element.height },
		auto,
	);
	const rect = manual ?? auto;
	return { x: rect.x, y: rect.y, w: rect.width, h: rect.height, manual: !!manual };
}

interface Pie3DLabelContext {
	chartData: PptxChartData;
	series: PptxChartSeries;
	geometry: Chart3DPieGeometry;
	frame: { width: number; height: number };
}

/** One slice's data label, its box or callout, and its leader line when it was dragged away. */
function pie3DLabel(
	{ chartData, series, geometry, frame }: Pie3DLabelContext,
	slice: Chart3DPieSlice,
	content: NonNullable<ReturnType<ReturnType<typeof pieLabelContent>>>,
): { label: SvgText; decorations: SvgPrimitive[] } {
	const i = slice.index;
	const position = resolveLabelPosition(chartData, series, i);
	const layout = findPointLabel(series, i)?.layout;
	const moved = hasManualLayoutFields(layout);
	const outside = chart3DPieLabelOutside(position, moved, slice.sweep);
	const base: SvgText = {
		kind: 'text',
		x: 0,
		y: 0,
		text: content.text,
		fill: content.color ?? (outside ? '#334155' : '#ffffff'),
		textAnchor: 'middle',
		dominantBaseline: 'central',
		...labelTextStyle(content, {
			fontSize: DEFAULT_CHART_DATA_LABEL_PX,
			...(outside ? {} : { fontWeight: 'bold' as const }),
		}),
	};
	const box = dataLabelBoxSize(base);
	const text = { w: box.w - DATA_LABEL_PAD_X * 2, h: box.h };
	const at = outside
		? chart3DPieOutsideLabel(slice, geometry, text)
		: { ...chart3DPieInsideLabel(slice, geometry, position), rim: undefined };
	const placed = applyLabelManualLayout(layout, frame, { x: at.x, y: at.y });
	const label: SvgText = { ...base, x: placed.x, y: placed.y };
	const rim = at.rim ?? {
		x: slice.scx + geometry.rx * Math.cos(slice.mid),
		y: slice.scy + geometry.ry * Math.sin(slice.mid),
	};
	const decorations = buildDataLabelDecorations(chartData, series, label, rim, false);
	const showLeaders =
		series.dataLabelOptions?.showLeaderLines ?? chartData.style?.dataLabels?.showLeaderLines;
	// Office draws a leader only to a label dragged away from its own place.
	if (outside && moved && showLeaders !== false) {
		const lines = content.text.split('\n').length;
		const step = label.fontSize * DATA_LABEL_LINE_HEIGHT;
		const points = chart3DPieLeader(
			rim,
			placed,
			{
				w: text.w,
				h: lines * step,
				lines,
				baseline: step / 2 + label.fontSize * CENTRAL_BASELINE,
			},
			true,
		);
		const style =
			series.dataLabelOptions?.leaderLineStyle ?? chartData.style?.dataLabels?.leaderLineStyle;
		decorations.unshift({
			kind: 'polyline',
			points: points.map((p) => `${p.x},${p.y}`).join(' '),
			fill: 'none',
			stroke: style?.strokeColor ?? DEFAULT_LEADER,
			strokeWidth: style?.strokeWidth ? style.strokeWidth * CHART_PX_PER_PT : 0.75,
		});
	}
	return { label, decorations };
}

/** The view model of a `pie3D` chart, in the chart frame's own pixels. */
export function buildPie3DViewModel(
	element: PptxElement,
	chartData: PptxChartData,
	categoryLabels: ReadonlyArray<string>,
): ChartViewModel {
	const svgWidth = Math.max(element.width, 1);
	const svgHeight = Math.max(element.height, 1);
	const chrome = pieChrome(chartData, categoryLabels, svgWidth, svgHeight, (i) =>
		pie3DSliceFill(chartData, i),
	);
	const series = chartData.series[0];
	if (!series) {
		return { svgWidth, svgHeight, ...chrome, primitives: [], dataLabels: [] };
	}
	// Office sizes a slice by its magnitude; a blank or non-numeric point has none.
	const values = series.values.map((v) => (Number.isFinite(v) ? Math.abs(v) : null));
	const percentBase = values.reduce<number>((sum, v) => sum + (v ?? 0), 0);
	const labelText =
		chartData.style?.hasDataLabels === true
			? pieLabelContent(chartData, series, percentBase)
			: undefined;
	const contents = values.map((v, i) =>
		v !== null && v > 0 && labelText ? labelText(i, series.values[i] ?? 0) : undefined,
	);
	const plot = pie3DPlot(element, chartData);
	const fit = chart3DPieFitArea(
		plot,
		plot.manual,
		contents.some((c) => c !== undefined),
	);
	const explosions = values.map((_v, i) => resolveDataPointExplosion(series, i) / 100);
	const maximum = Math.max(0, ...explosions);
	const view = chartData.view3D ?? {};
	const geometry = chart3DPieGeometry(fit, view, maximum);
	// The view's azimuth (`c:rotY`) turns the pie with its first slice angle.
	const start = (chartData.firstSliceAngle ?? 0) + ((view.rotY ?? 0) % 360);
	const slices = chart3DPieSlices(geometry, values, explosions, start);

	const primitives: SvgPrimitive[] = [];
	for (const { slice, part } of chart3DPiePaintOrder(slices, maximum > 0)) {
		const i = slice.index;
		const fill = pie3DSliceFill(chartData, i);
		const ref = { role: 'dataPoint' as const, seriesIndex: 0, pointIndex: i };
		const title = buildMarkTooltip(
			series.name,
			categoryLabels[i],
			series.values[i] ?? 0,
			series.numberFormat,
		);
		if (part === 'walls') {
			for (const wall of slice.walls) {
				const shade = shadeChart3DFace(fill, wall.face === 'cut' ? 'left' : 'right');
				primitives.push({
					kind: 'polygon',
					points: wall.points,
					fill: shade,
					stroke: shade,
					strokeWidth: 0.5,
					part: ref,
					title,
				});
			}
		} else {
			primitives.push({
				kind: 'path',
				d: slice.top,
				fill,
				...sliceOutline(chartData, series, i),
				part: ref,
				title,
			});
		}
	}

	const dataLabels: SvgText[] = [];
	const context = {
		chartData,
		series,
		geometry,
		frame: { width: element.width, height: element.height },
	};
	for (const slice of slices) {
		const content = contents[slice.index];
		if (!content) continue;
		const { label, decorations } = pie3DLabel(context, slice, content);
		dataLabels.push(label);
		primitives.push(...decorations);
	}
	return { svgWidth, svgHeight, ...chrome, primitives, dataLabels };
}
