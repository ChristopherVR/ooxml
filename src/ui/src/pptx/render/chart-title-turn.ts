/**
 * chart-title-turn.ts: the chart title's custom angle or text direction
 * (`c:title`'s `a:bodyPr/@rot`, `@vert`, also set by Text Options), as what a
 * binding puts on its one title `<text>` node.
 *
 * @module chart-title-turn
 */
import { chartTextOrientation } from 'ooxml-core/chart';
import type { ChartTextOrientation } from 'ooxml-core/chart';
import type { PptxChartData } from 'ooxml-core/pptx';

import { turnedTextBlock } from './chart-turned-text';

/** The most of the chart's height a turned title keeps for itself. */
const MAX_TITLE_SHARE = 0.5;

const r2 = (value: number): number => Math.round(value * 100) / 100;

/** How the title node is turned, and the upright box it then takes. */
export interface ChartTitleTurn {
	orientation: ChartTextOrientation;
	fontSize: number;
	/** The middle of the box. */
	centerX: number;
	centerY: number;
	width: number;
	height: number;
	/** SVG `transform` of the title node. */
	transform?: string;
	/** CSS `writing-mode` and `text-orientation` of the title node: letters stacked upright. */
	writingMode?: 'vertical-lr' | 'vertical-rl';
	textOrientation?: 'upright';
}

/** The authored turn of `chartData`'s title, or `undefined` for a level one. */
export function chartTitleOrientationOf(
	chartData: Pick<PptxChartData, 'elementFormats'> | undefined,
): ChartTextOrientation | undefined {
	const format = chartData?.elementFormats?.title;
	const text = format && !format.reset ? format.text : undefined;
	const orientation = text && chartTextOrientation(text.rotation, text.direction);
	return orientation && (orientation.angle !== 0 || orientation.stacked) ? orientation : undefined;
}

/** The upright box of a title drawn on one line (or in one column) and turned. */
export function turnedTitleSize(
	text: string,
	fontSize: number,
	orientation: ChartTextOrientation,
): { width: number; height: number } {
	const { width, height } = turnedTextBlock(text, fontSize, orientation);
	return { width, height };
}

/** The height a turned title of `height` keeps in a chart of `chartHeight`. */
export function turnedTitleBandHeight(height: number, chartHeight: number | undefined): number {
	return chartHeight === undefined ? height : Math.min(height, chartHeight * MAX_TITLE_SHARE);
}

/** The title node's anchor and turn with the middle of its box at (`centerX`, `centerY`). */
export function placeTurnedTitle(
	turn: Pick<ChartTitleTurn, 'orientation' | 'fontSize' | 'width' | 'height'>,
	centerX: number,
	centerY: number,
): { titleX: number; titleY: number; titleTurn: ChartTitleTurn } {
	const { orientation, fontSize, width, height } = turn;
	const { angle, stacked } = orientation;
	const x = r2(centerX);
	const y = r2(centerY);
	return {
		titleX: x,
		// Vertical text is centred on its own axis; level text sits on its baseline.
		titleY: stacked ? y : r2(centerY + fontSize * 0.35),
		titleTurn: {
			orientation,
			fontSize,
			width,
			height,
			centerX: x,
			centerY: y,
			...(angle ? { transform: `rotate(${r2(angle)}, ${x}, ${y})` } : {}),
			...(stacked
				? {
						writingMode: stacked === 'rtl' ? ('vertical-rl' as const) : ('vertical-lr' as const),
						textOrientation: 'upright' as const,
					}
				: {}),
		},
	};
}
