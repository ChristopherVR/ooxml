/** The borders of a table or cell as CSS and Word's own `mso-` properties give them. */
import { splitOutsideQuotes } from '../../text/css-rules';
import { parseCssColorHex } from '../../text/css-values';
import type { StBorder } from '../generated/wml-simple-types';
import type { TableBorders, TableBorderSide } from '../table-model';
import { eighthPoints } from '../units';
import { cssPoints } from './css';

export type Css = ReadonlyMap<string, string>;

export const SIDES = ['top', 'right', 'bottom', 'left'] as const;
export type Side = (typeof SIDES)[number];
export const tokensOf = (value: string) => splitOutsideQuotes(value, ' ', true).filter(Boolean);

/** A colour as `RRGGBB`, `auto` for the window's text colour; see-through ones on white. */
export function cssColour(value: string | undefined): string | undefined {
	const text = value?.trim().toLowerCase();
	if (!text) return undefined;
	if (text === 'windowtext' || text === 'auto') return 'auto';
	const hex = parseCssColorHex(text);
	const alpha = Number(/^rgba\([^)]*,\s*(0?\.\d+)\s*\)$/.exec(text)?.[1] ?? 1);
	if (!hex || !(alpha < 1)) return hex;
	return (hex.match(/../g) ?? [])
		.map((part) => Math.round(255 - (255 - parseInt(part, 16)) * alpha))
		.map((part) => part.toString(16).padStart(2, '0').toUpperCase())
		.join('');
}

/** `value` for the top, right, bottom and left, as a CSS shorthand gives them. */
export function perSide(value: string): Record<Side, string> {
	const [top = '', right = top, bottom = top, left = right] = tokensOf(value);
	return { top, right, bottom, left };
}

/** The line widths Word offers, in eighths of a point; not every border has them all. */
const ALL = [2, 4, 6, 8, 12, 18, 24, 36, 48];
const DOUBLE = [2, 4, 6, 12, 18, 24];
const SMALL_GAP = [12, 18, 24, 36, 48];
const RAISED = [6, 12, 18, 24, 36, 48];

type Style = readonly [style: StBorder, lines: number, gap: number, sizes: readonly number[]];

/**
 * Word's border by the name in its CSS, how many lines wide it is drawn, the points its gaps add
 * and its sizes: `double 2.25pt` is three widths of 0.75 pt. Measured in Word 16.0.20625 at 28 widths from 0.375 to 10.5 pt.
 */
const STYLES: Record<string, Style> = {
	none: ['nil', 1, 0, ALL],
	hidden: ['nil', 1, 0, ALL],
	solid: ['single', 1, 0, ALL],
	'solid-thick': ['thick', 1, 0, ALL],
	dotted: ['dotted', 1, 0, ALL],
	dashed: ['dashed', 1, 0, ALL],
	'dash-small-gap': ['dashSmallGap', 1, 0, ALL],
	'dot-dash': ['dotDash', 1, 0, ALL],
	'dot-dot-dash': ['dotDotDash', 1, 0, ALL],
	double: ['double', 3, 0, DOUBLE],
	triple: ['triple', 5, 0, DOUBLE],
	'thin-thick-small-gap': ['thinThickSmallGap', 1, 1.5, SMALL_GAP],
	'thick-thin-small-gap': ['thickThinSmallGap', 1, 1.5, SMALL_GAP],
	'thin-thick-thin-small-gap': ['thinThickThinSmallGap', 1, 3, SMALL_GAP],
	'thin-thick-medium-gap': ['thinThickMediumGap', 2, 0, ALL],
	'thick-thin-medium-gap': ['thickThinMediumGap', 2, 0, ALL],
	'thin-thick-thin-medium-gap': ['thinThickThinMediumGap', 3, 0, ALL],
	'thin-thick-large-gap': ['thinThickLargeGap', 1, 2.25, ALL],
	'thick-thin-large-gap': ['thickThinLargeGap', 1, 2.25, ALL],
	'thin-thick-thin-large-gap': ['thinThickThinLargeGap', 2, 3, ALL],
	wave: ['wave', 1, 2.25, [6, 12]],
	'double-wave': ['doubleWave', 1, 0, [6]],
	'dash-dot-stroked': ['dashDotStroked', 1, 0, [24]],
	'three-d-emboss': ['threeDEmboss', 1, 1.5, RAISED],
	'three-d-engrave': ['threeDEngrave', 1, 1.5, RAISED],
	groove: ['threeDEngrave', 1, 1.5, RAISED],
	ridge: ['threeDEmboss', 1, 1.5, RAISED],
	inset: ['inset', 1, 0, ALL],
	outset: ['outset', 1, 0, ALL],
};
/** On a cell, what CSS calls sunken Word calls raised. */
const OPPOSITE: Record<string, string> = { inset: 'outset', outset: 'inset' };
const WIDTHS: Record<string, number> = { thin: 0.75, medium: 3, thick: 4.5 };

interface Edge {
	style?: string;
	points?: number;
	colour?: string;
}

type Edges = Partial<Record<Side, Edge>>;

/** What a border shorthand names. */
const partsOf = (value: string): Edge =>
	Object.assign({}, ...tokensOf(value).map(edgePart)) as Edge;

function edgePart(token: string): Edge {
	const text = token.toLowerCase();
	if (Object.hasOwn(STYLES, text)) return { style: text };
	const points = Object.hasOwn(WIDTHS, text) ? WIDTHS[text]! : cssPoints(text);
	if (points !== undefined) return { points: Math.max(0, points) };
	const colour = cssColour(text);
	return colour ? { colour } : {};
}

function borderOf(edge: Edge, cell: boolean): TableBorderSide | undefined {
	if (!edge.style) return undefined;
	const name = cell ? (OPPOSITE[edge.style] ?? edge.style) : edge.style;
	const [style, lines, gap, sizes] = STYLES[name] ?? STYLES.none!;
	const points = edge.points ?? 0;
	if (style === 'nil' || points === 0) return { style: 'nil' };
	// The gap of a raised or sunken line grows with it.
	const gaps = sizes === RAISED && points > 5.8 ? gap * 2 : gap;
	const wanted = ((points - gaps) / lines) * 8;
	// The nearest size; halfway it is the smaller one, from 3 pt the larger one.
	const size =
		sizes.find(
			(each, at) => wanted < (each + (sizes[at + 1] ?? each)) / 2 + (each < 24 ? 0.01 : 0),
		) ?? sizes.at(-1)!;
	return {
		style,
		sizeEighthPoints: eighthPoints(size),
		color: edge.colour ?? 'auto',
	};
}

const PROPERTY = /^(mso-)?border(?:-(top|right|bottom|left))?(?:-(width|style|color))?(-alt)?$/;

/**
 * The borders of an element. Word draws half-point lines as whole pixels for browsers and keeps
 * the real ones beside them (`mso-border-alt`), which count where the browser has a line at all.
 * In a right-to-left table `left` is the first side.
 */
export function bordersOf(
	css: Css,
	base: Edge | undefined,
	of: { cell: boolean; mirrored: boolean },
): TableBorders | undefined {
	const drawn: Edges = {};
	const real: Edges = {};
	if (base) for (const side of SIDES) drawn[side] = base;
	for (const [name, value] of css) {
		const match = PROPERTY.exec(name);
		if (!match || Boolean(match[1]) !== Boolean(match[4])) continue;
		const edges = match[1] ? real : drawn;
		const own = match[2] as Side | undefined;
		const values = match[3] && !own ? perSide(value) : undefined;
		for (const side of own ? [own] : SIDES)
			edges[side] = match[3]
				? { ...edges[side], ...edgePart(values?.[side] || value) }
				: match[1]
					? partsOf(value)
					: { style: 'none', points: 3, colour: 'auto', ...partsOf(value) };
	}
	const out: TableBorders = {};
	const put = (side: keyof TableBorders, edge: Edge | undefined) => {
		const border = edge && borderOf(edge, of.cell);
		if (border) out[side] = border;
	};
	for (const side of SIDES) {
		const [seen, own] = [drawn[side], real[side]];
		const hidden = seen?.style === 'none' && !css.has(`mso-border-${side}-alt`);
		const to = of.mirrored ? ({ left: 'right', right: 'left' } as const)[side as 'left'] : side;
		put(to ?? side, own?.style && !hidden ? { colour: 'auto', points: 3, ...own } : seen);
	}
	for (const [name, side] of [
		['mso-border-insideh', 'insideH'],
		['mso-border-insidev', 'insideV'],
	] as const)
		put(side, css.has(name) ? partsOf(css.get(name)!) : undefined);
	return Object.keys(out).length ? out : undefined;
}
