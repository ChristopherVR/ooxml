// An element's declarations, in cascade order, resolved against its parent: the inherited text
// style (colour, size, families, weight, alignment...) and its own box (display, background,
// borders, padding, margins, width, vertical alignment).

import {
	cssBackgroundParts,
	cssBackgroundPosition,
	cssBackgroundRepeat,
	cssBackgroundSize,
	type BackgroundParts,
} from './css-background';
import {
	boxSides,
	cssBackground,
	cssBorderParts,
	cssColor,
	cssFamilies,
	cssFontSize,
	cssLength,
	cssTokens,
	cssUrl,
	cssWidth,
	resolvedBorder,
	type BorderParts,
	type CssWidth,
	type EmailBorder,
} from './css-values';
import type { Declarations } from './html-style';

/** Unset, text starts at the left, or at the right in a right-to-left paragraph. */
export type TextAlign = 'left' | 'center' | 'right' | 'justify' | 'end';

export interface TextState {
	/** `RRGGBB`; unset prints black. */
	color?: string;
	/** Points. */
	size: number;
	families: string[];
	bold: boolean;
	italic: boolean;
	underline: boolean;
	strike: boolean;
	align?: TextAlign;
	/** The declared base direction; unset, each paragraph's first strong letter decides. */
	direction?: 'ltr' | 'rtl';
	pre: boolean;
	transform?: 'uppercase' | 'lowercase';
	href?: string;
	/** The background of an enclosing inline element (a button-styled link), `RRGGBB`. */
	background?: string;
	backgroundPad?: number;
}

/** Top, right, bottom, left. */
export type Sides<T> = [T, T, T, T];

export interface BoxState {
	display?: string;
	hidden: boolean;
	background?: string;
	/** A background picture was named (never fetched). */
	backgroundImage: boolean;
	/** The URL of the background picture, with how it is repeated, placed and sized. */
	backgroundUrl?: string;
	backgroundParts: BackgroundParts;
	borders: Sides<EmailBorder | undefined>;
	padding: Sides<number>;
	margin: Sides<number | 'auto'>;
	width?: CssWidth;
	maxWidth?: number;
	/** `box-sizing: border-box`: the widths count the padding and the borders. */
	borderBox?: boolean;
	height?: number;
	valign?: 'top' | 'middle' | 'bottom';
	collapse: boolean;
	float?: 'left' | 'right';
	clear?: boolean;
	/** The direction the element itself declares. */
	direction?: 'ltr' | 'rtl' | 'auto';
}

const EDGES = ['top', 'right', 'bottom', 'left'] as const;

/** The size of a `font` shorthand (`bold 14px/1.4 Arial`), with its unit. */
const FONT_SIZE_TOKEN = /^\d[\d.]*(?:px|pt|em|rem|%|in|cm|mm|pc)(?:\/|$)/i;

const fontSizeOf = (declarations: Declarations, parent: number): number => {
	let size = parent;
	for (const [name, value] of declarations) {
		if (name === 'font-size') size = cssFontSize(value, parent) ?? size;
		else if (name === 'font') {
			const token = cssTokens(value).find((part) => FONT_SIZE_TOKEN.test(part));
			const resolved = token ? cssFontSize(token.split('/')[0], parent) : undefined;
			if (resolved !== undefined) size = resolved;
		}
	}
	return size;
};

/** Resolve `declarations` against the parent's text style. */
export function computeStyle(
	declarations: Declarations,
	parent: TextState,
): { text: TextState; box: BoxState } {
	const text: TextState = { ...parent };
	text.size = fontSizeOf(declarations, parent.size);
	const size = text.size;
	const box: BoxState = {
		hidden: false,
		backgroundImage: false,
		backgroundParts: {},
		borders: [undefined, undefined, undefined, undefined],
		padding: [0, 0, 0, 0],
		margin: [0, 0, 0, 0],
		collapse: false,
	};
	const borders: Sides<BorderParts> = [{}, {}, {}, {}];
	const setBorder = (edges: readonly number[], parts: BorderParts, replace: boolean) => {
		for (const edge of edges)
			borders[edge] = replace ? { ...parts } : { ...borders[edge], ...parts };
	};
	const length = (value: string) => cssLength(value, size);
	for (const [name, raw] of declarations) {
		const value = raw.trim();
		const lower = value.toLowerCase();
		switch (name) {
			case 'color': {
				const color = cssColor(value);
				if (color) text.color = color;
				break;
			}
			case 'font-family':
				text.families = cssFamilies(value);
				break;
			case 'font': {
				const tokens = cssTokens(value);
				const at = tokens.findIndex((part) => FONT_SIZE_TOKEN.test(part));
				if (at >= 0) text.families = cssFamilies(tokens.slice(at + 1).join(' '));
				text.bold = /\bbold|\b[6-9]00\b/.test(lower);
				text.italic = /\b(italic|oblique)\b/.test(lower);
				break;
			}
			case 'font-weight':
				text.bold = lower === 'bold' || lower === 'bolder' || Number(lower) >= 600;
				break;
			case 'font-style':
				text.italic = lower === 'italic' || lower === 'oblique';
				break;
			case 'text-decoration':
			case 'text-decoration-line':
				text.underline = lower.includes('underline');
				text.strike = lower.includes('line-through');
				break;
			case 'text-align':
				if (/^(left|center|right|justify)$/.test(lower)) text.align = lower as TextAlign;
				else if (lower === 'start') delete text.align;
				else if (lower === 'end') text.align = 'end';
				break;
			case 'direction':
				if (lower !== 'ltr' && lower !== 'rtl' && lower !== 'auto') break;
				box.direction = lower;
				if (lower === 'auto') delete text.direction;
				else text.direction = lower;
				break;
			case 'white-space':
				text.pre = lower === 'pre' || lower === 'pre-wrap' || lower === 'pre-line';
				break;
			case 'text-transform':
				if (lower === 'uppercase' || lower === 'lowercase') text.transform = lower;
				else if (lower === 'none') delete text.transform;
				break;
			case 'display':
				box.display = lower;
				break;
			case 'visibility':
				if (lower === 'hidden' || lower === 'collapse') box.hidden = true;
				break;
			case 'mso-hide':
				if (lower === 'all') box.hidden = true;
				break;
			case 'background':
			case 'background-color': {
				const background = cssBackground(value);
				if (name === 'background') {
					// The shorthand resets every part it does not name.
					box.backgroundImage = background.image;
					if (background.url) box.backgroundUrl = background.url;
					else delete box.backgroundUrl;
					box.backgroundParts = background.image
						? cssBackgroundParts(cssUrl(value).rest, size)
						: {};
				} else if (background.image) box.backgroundImage = true;
				if (background.color) box.background = background.color;
				else if (/^(none|transparent)$/.test(lower) || name === 'background') delete box.background;
				break;
			}
			case 'background-image': {
				const { url } = cssUrl(value);
				box.backgroundImage = url !== undefined;
				if (url) box.backgroundUrl = url;
				else delete box.backgroundUrl;
				break;
			}
			case 'background-repeat': {
				const repeat = cssBackgroundRepeat(value);
				if (repeat) box.backgroundParts.repeat = repeat;
				break;
			}
			case 'background-size': {
				const backgroundSize = cssBackgroundSize(value, size);
				if (backgroundSize) box.backgroundParts.size = backgroundSize;
				break;
			}
			case 'background-position': {
				const position = cssBackgroundPosition(value, size);
				if (position) box.backgroundParts.position = position;
				break;
			}
			case 'border':
				setBorder([0, 1, 2, 3], cssBorderParts(value, size), true);
				break;
			case 'border-width':
			case 'border-style':
			case 'border-color': {
				const sides = boxSides(value);
				if (sides)
					sides.forEach((side, edge) => setBorder([edge], cssBorderParts(side, size), false));
				break;
			}
			case 'float':
				if (lower === 'left' || lower === 'right') box.float = lower;
				else delete box.float;
				break;
			case 'clear':
				box.clear = /^(left|right|both|all)$/.test(lower);
				break;
			case 'border-collapse':
				box.collapse = lower === 'collapse';
				break;
			case 'padding':
			case 'margin': {
				const sides = boxSides(value);
				if (!sides) break;
				sides.forEach((side, edge) => {
					const points = length(side);
					if (name === 'padding') {
						if (points !== undefined) box.padding[edge] = Math.max(0, points);
					} else if (side.toLowerCase() === 'auto') box.margin[edge] = 'auto';
					else if (points !== undefined) box.margin[edge] = points;
				});
				break;
			}
			case 'width':
				if (lower === 'auto') delete box.width;
				else {
					const width = cssWidth(value, size);
					if (width) box.width = width;
				}
				break;
			case 'box-sizing':
				box.borderBox = lower === 'border-box';
				break;
			case 'max-width': {
				const points = length(value);
				if (points !== undefined && points > 0) box.maxWidth = points;
				break;
			}
			case 'height': {
				const points = length(value);
				if (points !== undefined && points >= 0) box.height = Math.min(points, 2000);
				break;
			}
			case 'vertical-align':
				if (lower === 'top' || lower === 'bottom') box.valign = lower;
				else if (lower === 'middle' || lower === 'center') box.valign = 'middle';
				break;
			default: {
				const edge =
					/^(border|padding|margin)-(top|right|bottom|left)(?:-(width|style|color))?$/.exec(name);
				if (!edge) break;
				const index = EDGES.indexOf(edge[2] as (typeof EDGES)[number]);
				if (edge[1] === 'border') setBorder([index], cssBorderParts(value, size), !edge[3]);
				else if (edge[1] === 'margin' && lower === 'auto') box.margin[index] = 'auto';
				else {
					const points = length(value);
					if (points === undefined) break;
					if (edge[1] === 'padding') box.padding[index] = Math.max(0, points);
					else box.margin[index] = points;
				}
			}
		}
	}
	if (box.display === 'none') box.hidden = true;
	box.borders = borders.map((parts) => resolvedBorder(parts, text.color ?? '000000')) as Sides<
		EmailBorder | undefined
	>;
	return { text, box };
}
