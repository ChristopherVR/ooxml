/**
 * chart-tick-label-turn.ts: tick labels with a custom angle or text direction
 * (`c:txPr/a:bodyPr/@rot`, `@vert`): the depth the plot layout keeps for them
 * and where each is drawn.
 *
 * @module chart-tick-label-turn
 */
import { chartTextOrientation, chartTurnFactors } from 'ooxml-core/chart';
import type { ChartTextOrientation } from 'ooxml-core/chart';
import type { PptxChartAxisFormatting, PptxChartData } from 'ooxml-core/pptx';

import { DEFAULT_CHART_TEXT_PX, chartFontPx } from './chart-font';
import { chartAxisLabelIndexes, chartPlotBounds } from './chart-format/chart-format-geometry';
import { effectiveTextFormat } from './chart-format/chart-format-text-options';
import type { SvgText } from './chart-svg-primitives';
import { chartTitleReservePx } from './chart-title-band';
import { fitTextToWidth, turnedTextBlock } from './chart-turned-text';
import { formatAxisValue } from './chart-view-model-scale';
import type { ChartViewModel } from './chart-view-model-types';
import { estimateTextWidth } from './text-wrap-estimate';

const LINE_HEIGHT = 1.2;
/** The most of the chart's height that turned labels under or over the plot may take. */
const MAX_DEPTH_SHARE = 0.4;

const r2 = (value: number): number => Math.round(value * 100) / 100;

/** How axis `axisIndex`'s tick labels are turned, or `undefined` when they are level. */
export function tickLabelOrientation(
	data: PptxChartData,
	axisIndex: number,
): ChartTextOrientation | undefined {
	const text = axisIndex >= 0 ? effectiveTextFormat(data, `axis:${axisIndex}`) : undefined;
	const orientation = text && chartTextOrientation(text.rotation, text.direction);
	return orientation && (orientation.angle !== 0 || orientation.stacked) ? orientation : undefined;
}

/** The length of a label whose turned box stays within `depth`. */
function lengthWithin(depth: number, fontPx: number, angle: number): number {
	const { cos, sin } = chartTurnFactors(angle);
	return sin ? Math.max(fontPx, (depth - cos * fontPx * LINE_HEIGHT) / sin) : Infinity;
}

/** The letters that fit in a stacked label of `depth`, the last one an ellipsis when cut. */
function stackedLabel(text: string, depth: number, fontPx: number): string {
	const letters = Array.from(text);
	const most = Math.max(1, Math.floor(depth / (fontPx * LINE_HEIGHT)));
	return letters.length > most ? `${letters.slice(0, most - 1).join('')}…` : text;
}

/** The deepest that turned labels under or over the plot may go, clear of the chart's title. */
function depthLimit(chartData: PptxChartData, svgHeight: number): number {
	return (svgHeight - chartTitleReservePx(chartData, svgHeight)) * MAX_DEPTH_SHARE;
}

/** The labels to measure: the categories, or a value as long as the largest of the series. */
function measuredLabels(chartData: PptxChartData, axis: PptxChartAxisFormatting): string[] {
	if (axis.axisType !== 'valAx') {
		return chartData.categories;
	}
	const largest = chartData.series.reduce(
		(most, series) =>
			(series.xValues ?? series.values).reduce(
				(max, value) => Math.max(max, Math.abs(value)),
				most,
			),
		0,
	);
	return [formatAxisValue(largest, axis.numFmt?.formatCode)];
}

/**
 * The depth of the tick labels under the plot when they are turned, or 0 when
 * they are level or not drawn. In a transposed bar chart those are the values.
 */
export function turnedLabelDepth(
	chartData: PptxChartData,
	svgHeight: number,
	horizontalBars: boolean,
): number {
	const labelled = chartAxisLabelIndexes(chartData);
	const index = horizontalBars ? labelled.value : labelled.category;
	const orientation = tickLabelOrientation(chartData, index);
	const axis = chartData.axes?.[index];
	if (!orientation || !axis || axis.tickLblPos === 'none') {
		return 0;
	}
	const fontPx = axis.fontSize !== undefined ? chartFontPx(axis.fontSize) : DEFAULT_CHART_TEXT_PX;
	const limit = depthLimit(chartData, svgHeight);
	const { angle, stacked } = orientation;
	const { cos, sin } = chartTurnFactors(angle);
	const line = fontPx * LINE_HEIGHT;
	const deepest = measuredLabels(chartData, axis).reduce((most, label) => {
		const depth = stacked
			? turnedTextBlock(stackedLabel(label, limit, fontPx), fontPx, orientation).height
			: sin * estimateTextWidth(label, fontPx) + cos * line;
		return Math.max(most, depth);
	}, line);
	return Math.min(limit, deepest);
}

/**
 * Turn tick labels laid out level. Labels of a horizontal axis hang from the
 * end nearest the plot; those of a vertical one keep that end, or their
 * middle at a quarter turn. A label too long for its band ends in an ellipsis.
 */
export function turnTickLabels(
	texts: readonly SvgText[],
	orientation: ChartTextOrientation | undefined,
	vm: ChartViewModel,
	data: PptxChartData,
	vertical: boolean,
): SvgText[] {
	if (!orientation) {
		return [...texts];
	}
	const { angle, stacked } = orientation;
	const { cos } = chartTurnFactors(angle);
	const bounds = chartPlotBounds(vm);
	const middle = bounds ? (bounds.top + bounds.bottom) / 2 : vm.svgHeight / 2;
	const depth = depthLimit(data, vm.svgHeight);
	return texts.flatMap((node): SvgText[] => {
		// A title or display units caption in the same list keeps its own turn.
		if (node.transform) {
			return [node];
		}
		const { fontSize } = node;
		const above = !vertical && node.y < middle;
		// Where the level label started, on the side of the plot.
		const edge = vertical ? node.y : above ? node.y + 0.2 * fontSize : node.y - 0.8 * fontSize;
		const outward = vertical ? (node.textAnchor === 'end' ? -1 : 1) : above ? -1 : 1;
		if (stacked) {
			const block = turnedTextBlock(
				stackedLabel(node.text, depth, fontSize),
				fontSize,
				orientation,
			);
			const nodes = vertical
				? block.at(node.x + (outward * block.width) / 2, edge)
				: block.at(node.x, edge + (outward * block.height) / 2);
			const { dominantBaseline: _baseline, ...style } = node;
			return nodes.map((letter) => ({ ...style, ...letter }));
		}
		const text = vertical
			? node.text
			: fitTextToWidth(node.text, lengthWithin(depth, fontSize, angle), fontSize);
		const quarter = cos === 0;
		const x = r2(vertical && quarter ? node.x + outward * 0.6 * fontSize : node.x);
		const y = r2(vertical ? edge : edge + outward * cos * 0.6 * fontSize);
		const textAnchor = vertical
			? quarter
				? 'middle'
				: node.textAnchor
			: angle < 0 === above
				? 'start'
				: 'end';
		return [
			{
				...node,
				x,
				y,
				text,
				textAnchor,
				dominantBaseline: 'central',
				transform: `rotate(${r2(angle)}, ${x}, ${y})`,
			},
		];
	});
}
