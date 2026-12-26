/**
 * chart-axis-title-layout.ts: which side of the plot each axis title sits on,
 * how it is turned (`a:bodyPr/@rot`, `@vert`), the band the plot layout keeps
 * for it and where it is drawn.
 *
 * @module chart-axis-title-layout
 */
import { chartTurnFactors } from 'ooxml-core/chart';
import type { PptxChartAxisFormatting, PptxChartData } from 'ooxml-core/pptx';

import { DEFAULT_CHART_TEXT_PX, chartFontPx } from './chart-font';
import type { SvgText } from './chart-svg-primitives';
import { turnedTextBlock } from './chart-turned-text';
import type { TurnedTextBlock } from './chart-turned-text';
import type { PlotLayout } from './chart-view-model-types';

/** The gap between the tick labels and a title under or over them. */
const LABEL_GAP = 2;
/** Room on the outer side of a title that runs across its band. */
const ACROSS_GAP = 4;
/** Numeric tick labels seldom fill their band; a title beside them uses this much of it. */
const NUMERIC_BAND_SLACK = 8;
/** The plot layout's own margin at the edge of the chart. */
const EDGE_MARGIN = 8;
/** The most of the chart a title that runs across its band may take before it wraps. */
const ACROSS_SHARE = 0.5;

/** Room between the plot and an axis title on each side, for the tick labels. */
export interface AxisLabelBands {
	bottom: number;
	top: number;
	/** The band of the second category axis, over the plot. */
	secondaryTop: number;
	left: number;
	right: number;
	/** The left labels are category text, which fills its band. */
	leftIsText: boolean;
}

export interface AxisTitleOptions {
	/** The plot is transposed: categories run up the side (`c:barDir val="bar"`). */
	horizontalBars?: boolean;
	/** The primary horizontal axis has its labels over the plot. */
	horizontalAtTop?: boolean;
	/** The primary vertical axis has its labels right of the plot. */
	verticalAtRight?: boolean;
	/** The height the plot and the titles under or over it share; the chart's own by default. */
	depth?: number;
	bands?: Partial<AxisLabelBands>;
}

/** One axis title, laid out except for the final plot rectangle. */
export interface AxisTitlePlan {
	axis: PptxChartAxisFormatting;
	side: 'l' | 'r' | 't' | 'b';
	/** The secondary value axis, whose title is drawn with that axis. */
	secondaryValue: boolean;
	block: TurnedTextBlock;
	/** From the plot's edge to the middle of the title. */
	distance: number;
	/** The room the title needs that the tick label bands do not already leave. */
	reserve: number;
}

const DEFAULT_BANDS: AxisLabelBands = {
	bottom: 24,
	top: 24,
	secondaryTop: 16,
	left: 40,
	right: 40,
	leftIsText: false,
};

function isHorizontal(axis: PptxChartAxisFormatting, horizontalBars: boolean): boolean {
	const category = axis.axisType === 'catAx' || axis.axisType === 'dateAx';
	if (horizontalBars) {
		return !category;
	}
	// A scatter chart's x axis is a value axis under or over the plot.
	return category || axis.axPos === 'b' || axis.axPos === 't';
}

/** Lay out the titles of `chartData`'s axes in a chart of `frame` size. */
export function planAxisTitles(
	chartData: Pick<PptxChartData, 'axes'>,
	frame: { width: number; height: number },
	options: AxisTitleOptions = {},
): AxisTitlePlan[] {
	const axes = (chartData.axes ?? []).filter((axis) => axis.axisType !== 'serAx');
	if (!axes.some((axis) => axis.titleText)) {
		return [];
	}
	const bands = { ...DEFAULT_BANDS, ...options.bands };
	const horizontalBars = options.horizontalBars ?? false;
	const horizontal = axes.filter((axis) => isHorizontal(axis, horizontalBars));
	const vertical = axes.filter((axis) => !horizontal.includes(axis));
	const primaryX = horizontal.find((axis) => axis.axPos !== 't') ?? horizontal[0];
	const primaryY = vertical.find((axis) => axis.axPos !== 'r') ?? vertical[0];

	return axes.flatMap((axis): AxisTitlePlan[] => {
		if (!axis.titleText) {
			return [];
		}
		const alongX = horizontal.includes(axis);
		const primary = axis === primaryX || axis === primaryY;
		const side = alongX
			? primary && !options.horizontalAtTop
				? 'b'
				: 't'
			: primary && !options.verticalAtRight
				? 'l'
				: 'r';
		const orientation = axis.titleOrientation ?? { angle: alongX ? 0 : -90 };
		// Stacked letters run a quarter turn on from the text's own direction.
		const { cos, sin } = chartTurnFactors(orientation.angle + (orientation.stacked ? 90 : 0));
		const [length, depth] = alongX
			? [frame.width, options.depth ?? frame.height]
			: [frame.height, frame.width];
		const [along, across] = alongX ? [cos, sin] : [sin, cos];
		// A title along its own side stays on one line.
		const room =
			across === 0
				? orientation.stacked
					? length
					: Infinity
				: Math.min(along ? length / along : Infinity, (depth * ACROSS_SHARE) / across);
		const fontSize =
			axis.fontSize !== undefined ? chartFontPx(axis.fontSize) : DEFAULT_CHART_TEXT_PX;
		const block = turnedTextBlock(axis.titleText, fontSize, orientation, room);
		const size = (alongX ? block.height : block.width) + (across === 0 ? 0 : ACROSS_GAP);

		let inner: number;
		let reserve: number;
		if (alongX) {
			inner = (side === 'b' ? bands.bottom : primary ? bands.top : bands.secondaryTop) + LABEL_GAP;
			reserve = size + 2 * LABEL_GAP;
		} else {
			// A secondary axis shows its display units between the labels and the title.
			const units = side === 'r' && axis.displayUnits ? 20 : 0;
			const slack = side === 'l' && bands.leftIsText ? 0 : NUMERIC_BAND_SLACK;
			inner = (side === 'l' ? bands.left : bands.right) + units - slack;
			reserve = Math.max(0, size + units - slack - EDGE_MARGIN);
		}
		return [
			{
				axis,
				side,
				secondaryValue: !alongX && !primary,
				block,
				distance: inner + size / 2,
				reserve,
			},
		];
	});
}

/** The text nodes of `plan`'s title beside the final plot rectangle, kept inside the chart. */
export function axisTitleTexts(
	plan: AxisTitlePlan,
	layout: PlotLayout,
	style: Pick<SvgText, 'fill'> & Partial<Pick<SvgText, 'fontWeight' | 'fontFamily' | 'fontStyle'>>,
): SvgText[] {
	const { side, distance, block } = plan;
	const inside = (value: number, half: number, size: number): number =>
		half * 2 >= size ? size / 2 : Math.min(Math.max(value, half), size - half);
	const alongX = side === 't' || side === 'b';
	const x = alongX
		? (layout.plotLeft + layout.plotRight) / 2
		: side === 'l'
			? layout.plotLeft - distance
			: layout.plotRight + distance;
	const y = !alongX
		? (layout.plotTop + layout.plotBottom) / 2
		: side === 't'
			? layout.plotTop - distance
			: layout.plotBottom + distance;
	const nodes = block.at(
		inside(x, block.width / 2, layout.svgWidth),
		inside(y, block.height / 2, layout.svgHeight),
	);
	return nodes.map((node) => ({ ...node, ...style }));
}
