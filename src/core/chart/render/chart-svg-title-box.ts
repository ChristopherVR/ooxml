// Places a chart or axis title on one side of an area, turned as its text body asks, and measures
// the band to reserve for the turned box.
import { chartTurnFactors, turnedBoxSize, type ChartTextOrientation } from '../text-orientation';
import {
	hasManualLayoutFields,
	resolveManualLayoutRect,
	type ChartFrameSize,
	type ChartManualLayout,
} from '../manual-layout';
import { chartStackedTitleSvg } from './chart-svg-stacked-text';
import type { ChartSvgOptions } from './chart-svg-text-metrics';
import { chartRichTitleSvg } from './chart-svg-title-text';
import { n, type Rect } from './chart-svg-util';
import type { ChartViewModel } from './chart-view';

export type ChartTitleSide = 'l' | 'r' | 't' | 'b';

/** The gap between the edge of the area and the title box. */
const EDGE_GAP = 4;
/** The most of the area a title that does not follow its side may take before it wraps. */
const ACROSS_SHARE = 0.5;
/** The share of its side an automatic title wraps at; a turned one has its own limit instead. */
const AUTOMATIC_WRAP = 0.8;

/** The angle a title has when its text body does not say: it runs along its side. */
const automaticAngle = (side: ChartTitleSide): number =>
	side === 'l' ? -90 : side === 'r' ? 90 : 0;

export interface ChartTitleBoxInput {
	title: Pick<ChartViewModel, 'title' | 'titleText' | 'appearance'>;
	part: 'title' | 'axisTitle';
	side: ChartTitleSide;
	area: Rect;
	frame: ChartFrameSize;
	options: ChartSvgOptions;
	orientation?: ChartTextOrientation | undefined;
	layout?: ChartManualLayout | undefined;
	/** The length an automatic title wraps against, when it is not the side's own. */
	wrapLength?: number;
	/** Room kept between the box and the outer edge. */
	outsideMargin?: number;
}

export interface ChartTitleBox {
	/** The title's paint, in the coordinates {@link transform} maps to the chart. */
	markup: string;
	transform: string;
	/** The depth of the turned box across its side. */
	across: number;
	/** The depth to reserve in the area. */
	band: number;
}

/** The length of text whose turned box still fits the side and leaves room for the plot. */
function textRoom(length: number, depth: number, along: number, across: number): number {
	return Math.max(
		24,
		Math.min(
			along ? length / along : Infinity,
			across ? (depth * ACROSS_SHARE) / across : Infinity,
		),
	);
}

export function chartTitleBox(input: ChartTitleBoxInput): ChartTitleBox | undefined {
	const { title, part, side, area, frame, options, layout, outsideMargin = 0 } = input;
	if (!title.title) return undefined;
	const vertical = side === 'l' || side === 'r';
	const length = vertical ? area.h : area.w;
	const depth = vertical ? area.w : area.h;
	const { angle, stacked } = input.orientation ?? {
		angle: automaticAngle(side),
		stacked: undefined,
	};
	// Stacked letters run a quarter turn on from the text's own direction.
	const { cos, sin } = chartTurnFactors(stacked ? angle + 90 : angle);
	const along = vertical ? sin : cos;
	const across = vertical ? cos : sin;
	const follows = across === 0;
	const room = follows ? length : textRoom(length, depth, along, across);
	const plain = {
		title: title.title,
		// An explicit body keeps a short chart title on this path.
		titleText: title.titleText ?? {
			paragraphs: [{ runs: [{ text: title.title, appearance: title.appearance?.[part] ?? {} }] }],
		},
		...(title.appearance ? { appearance: title.appearance } : {}),
	};
	const box = stacked
		? chartStackedTitleSvg(plain, room, options, part, stacked)
		: chartRichTitleSvg(
				plain,
				room,
				options,
				depth,
				part,
				follows ? (input.wrapLength ?? length) : room / AUTOMATIC_WRAP,
			);
	if (!box) return undefined;
	const { bounds } = box;
	const size = turnedBoxSize(bounds.width, bounds.height, angle);
	const acrossSize = vertical ? size.width : size.height;
	// Text that ends at the band keeps the same gap to the tick labels as to the outer edge.
	const gap = follows && !stacked ? 0 : EDGE_GAP;
	const band = Math.min(depth - 4, Math.max(24, acrossSize + gap) + outsideMargin);
	const inset = EDGE_GAP + acrossSize / 2;
	let x =
		side === 'l' ? area.x + inset : side === 'r' ? area.x + area.w - inset : area.x + area.w / 2;
	let y =
		side === 't'
			? area.y + inset
			: side === 'b'
				? area.y + area.h - band + inset
				: area.y + area.h / 2;
	if (hasManualLayoutFields(layout)) {
		// Manual positions describe the physical chart frame, after rotating the title box.
		const automatic = { x: x - size.width / 2, y: y - size.height / 2, ...size };
		const manual = resolveManualLayoutRect(layout, frame, automatic);
		if (manual) {
			x += manual.x - automatic.x;
			y += manual.y - automatic.y;
		}
	}
	const radians = (angle * Math.PI) / 180;
	const centreX = bounds.x + bounds.width / 2;
	const centreY = bounds.y + bounds.height / 2;
	const left = x - centreX * Math.cos(radians) + centreY * Math.sin(radians);
	const top = y - centreX * Math.sin(radians) - centreY * Math.cos(radians);
	return {
		markup: box.markup,
		transform: `translate(${n(left)} ${n(top)})${angle ? ` rotate(${n(angle)})` : ''}`,
		across: acrossSize,
		band,
	};
}
