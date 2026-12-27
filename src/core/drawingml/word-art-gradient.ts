/**
 * WordArt's gradient, along a line or a path: its stops, each an sRGB or theme colour at a position,
 * read from DrawingML (`a:gradFill`) and Word 2010 (`w14:gradFill`). `word-art-theme.ts` resolves its
 * theme colours and `word-art-write.ts` writes it, so a loader takes neither.
 * A plain two-colour gradient keeps the short form (`fill` to `end`); anything else lists `stops`,
 * and `fill` and `end` are then its first and last colours, for callers that show one colour.
 */
import { NS, elements, first, type XmlElement } from '../xml/index';
import { sortGradientStops } from './gradient-stop-edit';
import { parseDrawingColor } from './drawing-color';
import type { DrawingColor } from './types';

/** One stop: `position` in 1/1000 percent (0 to 100000). */
export interface WordArtGradientStop {
	position: number;
	color: DrawingColor;
}

/** How far from each side the middle of a gradient along a path is, in 1/1000 percent. */
export type WordArtGradientFocus = readonly [
	left: number,
	top: number,
	right: number,
	bottom: number,
];

/** What a gradient follows when it is not a line: rings, or the sides of the text's box. */
export interface WordArtGradientPath {
	path?: 'circle' | 'rect' | 'shape' | undefined;
	/** Where the path starts; the top left corner without it. */
	focus?: WordArtGradientFocus | undefined;
}

/** Gradient with a DrawingML clockwise angle in 1/60000 degrees, which one along a path leaves at 0. */
export interface WordArtGradient extends WordArtGradientPath {
	/** The last colour as sRGB (`RRGGBB`). */
	end: string;
	angle: number;
	/** Every stop in order, when the gradient is more than the style's fill running to `end`. */
	stops?: WordArtGradientStop[];
}

export const MAX_WORD_ART_GRADIENT_STOPS = 32;
/** At most this many changes to one colour. */
const MAX_TRANSFORMS = 8;
/** The theme colours either namespace names; `word-art-theme.ts` has the Office theme's values. */
const SCHEME = /^(?:(?:bg|tx|lt|dk)[12]|accent[1-6]|(?:folH|h)link)$/;
/** The colour changes both namespaces define with a `val`; `alpha` is the opacity, as in DrawingML. */
const TRANSFORMS = /^(?:alpha|tint|shade|hueMod|sat(?:Off|Mod)?|lum(?:Off|Mod)?)$/;

export function wordArtRgb(color: unknown): string | undefined {
	return typeof color === 'string' && /^[0-9a-f]{6}$/i.test(color)
		? color.toUpperCase()
		: undefined;
}

export const wordArtSrgb = (value: string): DrawingColor => ({
	kind: 'srgb',
	value,
	transforms: [],
});

/** A stop's colour as `RRGGBB`: `wordArtColors(theme)` of `word-art-theme.ts` knows them all. */
export type WordArtColors = (color: DrawingColor) => string;

/** Knows plain sRGB colours only; any other is black, its changes left out. */
export const plainWordArtColor: WordArtColors = ({ kind, value }) =>
	kind === 'srgb' ? value : '000000';

/** The opacity of a colour, 0 to 1. */
export const wordArtOpacity = (color: DrawingColor | undefined): number => {
	const alpha = color?.transforms.find(({ name }) => name === 'alpha');
	return alpha ? Math.min(Math.max(Number(alpha.value) / 100000, 0), 1) || 0 : 1;
};

export const isPlainWordArtColor = ({ kind, transforms }: DrawingColor): boolean =>
	kind === 'srgb' && !transforms.length;

/** Whether `value` is a whole number from 0 to `max`. */
const within = (value: number | undefined, max: number): boolean =>
	Number.isInteger(value) && value! >= 0 && value! <= max;

/** A colour a WordArt fill or gradient can hold and save, or `undefined`. */
export function normalizeWordArtColor(color: DrawingColor | undefined): DrawingColor | undefined {
	const { kind, value = '', transforms } = color ?? {};
	const known = kind === 'srgb' ? wordArtRgb(value) : SCHEME.test(value) && value;
	return (kind === 'srgb' || kind === 'scheme') &&
		known &&
		Array.isArray(transforms) &&
		transforms.length <= MAX_TRANSFORMS &&
		transforms.every((item) => TRANSFORMS.test(item.name) && /^-?\d{1,9}$/.test(item.value))
		? { kind, value: known, transforms }
		: undefined;
}

function normalizeStops(
	stops: readonly WordArtGradientStop[] | undefined,
): WordArtGradientStop[] | undefined {
	if (!Array.isArray(stops) || stops.length < 2 || stops.length > MAX_WORD_ART_GRADIENT_STOPS)
		return undefined;
	const result = stops.flatMap((stop) => {
		const color = normalizeWordArtColor(stop?.color);
		return color && within(stop.position, 100000) ? [{ position: stop.position, color }] : [];
	});
	return result.length === stops.length ? sortGradientStops(result) : undefined;
}

const isAngle = (angle: number): boolean => within(angle, 21599999);

/** The path of a gradient, nothing for one along a line, or `undefined` for one that is not valid. */
function normalizePath({ path, focus }: WordArtGradientPath): WordArtGradientPath | undefined {
	if (path === undefined) return {};
	if (path !== 'circle' && path !== 'rect' && path !== 'shape') return undefined;
	if (focus === undefined) return { path };
	return Array.isArray(focus) &&
		focus.length === 4 &&
		focus.every((side) => Number.isInteger(side) && Math.abs(side) <= 1e6)
		? { path, focus }
		: undefined;
}

/** A valid gradient, or `undefined`. A bad stop list makes the whole gradient invalid. */
export function normalizeWordArtGradient(
	gradient: WordArtGradient | undefined,
): WordArtGradient | undefined {
	const end = wordArtRgb(gradient?.end);
	if (!gradient || !end || !isAngle(gradient.angle)) return undefined;
	const { angle } = gradient;
	const path = normalizePath(gradient);
	if (!path || gradient.stops === undefined) return path && { end, angle, ...path };
	const stops = normalizeStops(gradient.stops);
	return stops && { end, angle, stops, ...path };
}

/** The fill of one colour, which is kept as `fillColor` when `fill` cannot say it all. */
export const wordArtSolidFill = (
	color: DrawingColor,
	rgb = plainWordArtColor,
): Omit<GradientPaintSource, 'gradient'> => ({
	fill: rgb(color),
	...(!isPlainWordArtColor(color) && { fillColor: color }),
});

/** The fill and gradient of a stop list, in the short form when that says the same. */
export function wordArtGradientFrom(
	stops: readonly WordArtGradientStop[],
	angle: number,
	rgb = plainWordArtColor,
	along: WordArtGradientPath = {},
): { fill: string; gradient: WordArtGradient } | undefined {
	const sorted = normalizeStops(stops);
	const path = normalizePath(along);
	if (!sorted || !path || !isAngle(angle)) return undefined;
	const [from, to] = [sorted[0]!, sorted.at(-1)!];
	const short =
		sorted.length === 2 &&
		from.position === 0 &&
		to.position === 100000 &&
		sorted.every(({ color }) => isPlainWordArtColor(color));
	const gradient = { end: rgb(to.color), angle, ...(!short && { stops: sorted }), ...path };
	return { fill: rgb(from.color), gradient };
}

/** Reads attributes of `namespace`: DrawingML's are unqualified, Word 2010's are not. */
export const wordArtAttribute =
	(namespace: string) =>
	(node: XmlElement | undefined, name: string): string | undefined =>
		(namespace === NS.a ? node?.getAttribute(name) : node?.getAttributeNS(namespace, name)) ||
		undefined;

function readColor(parent: XmlElement | undefined, namespace: string): DrawingColor | undefined {
	const nodes = parent ? elements(parent) : [];
	const node = nodes[0];
	if (nodes.length !== 1 || node?.namespaceURI !== namespace) return undefined;
	const color = parseDrawingColor(node, wordArtAttribute(namespace));
	return normalizeWordArtColor(color && wordArtColorIn(color, namespace));
}

/** Word 2010's `alpha` is how transparent a colour is: turned over to the opacity, and back. */
export const wordArtColorIn = (color: DrawingColor, namespace: string): DrawingColor =>
	namespace === NS.a
		? color
		: {
				...color,
				transforms: color.transforms.map((item) =>
					item.name === 'alpha' ? { ...item, value: String(100000 - Number(item.value)) } : item,
				),
			};

/**
 * Reads solid and gradient text fills in DrawingML or Word 2010. A colour this editor cannot write
 * back gives `undefined`, so the caller keeps the source markup. `rgb` gives the fill and end of theme colours.
 */
export function readWordArtFill(
	parent: XmlElement | undefined,
	namespace: string,
	rgb?: WordArtColors,
): GradientPaintSource | undefined {
	const attr = wordArtAttribute(namespace);
	const node = first(parent, 'gradFill', namespace);
	if (!node) {
		const color = readColor(first(parent, 'solidFill', namespace), namespace);
		return color && wordArtSolidFill(color, rgb);
	}
	const list = first(node, 'gsLst', namespace);
	const stops = (list ? elements(list) : []).map((item) => ({
		position: Number(attr(item, 'pos')),
		color: readColor(item, namespace),
	}));
	const line = first(node, 'lin', namespace);
	const path = first(node, 'path', namespace);
	if (!line && !path) return undefined;
	const rect = first(path, 'fillToRect', namespace);
	const along = path && {
		path: attr(path, 'path') as WordArtGradientPath['path'],
		...(rect && { focus: SIDES.map((side) => Number(attr(rect, side) ?? 0)) as never }),
	};
	// `wordArtGradientFrom` refuses the list when a stop has no position or colour.
	const angle = Number(attr(line, 'ang') ?? 0);
	return wordArtGradientFrom(stops as WordArtGradientStop[], angle, rgb, along);
}

/** The attributes of `fillToRect`, in the order of a focus. */
export const SIDES = ['l', 't', 'r', 'b'] as const;

/** A gradient ready to paint: sRGB `RRGGBB` colours at offsets from 0 to 1. */
export interface WordArtGradientPaint {
	angle: number;
	stops: { offset: number; color: string; opacity?: number }[];
	/** Where a gradient along a path starts, from 0 to 1 of the width and height, and what it follows. */
	center?: { x: number; y: number; circle: boolean };
}

/** The gradient as a CSS image. */
export function wordArtGradientCss({ angle, stops, center }: WordArtGradientPaint): string {
	const colors = stops.map(({ offset, color, opacity = 1 }) => {
		const alpha = Math.round(opacity * 255);
		const hex = alpha < 255 ? alpha.toString(16).padStart(2, '0') : '';
		return `#${color}${hex} ${Math.round(offset * 1e5) / 1e3}%`;
	});
	const place = center
		? `${center.circle ? 'circle farthest-corner' : 'ellipse farthest-side'} at ${center.x * 100}% ${center.y * 100}%`
		: `${angle / 60000 + 90}deg`;
	return `${center ? 'radial' : 'linear'}-gradient(${place},${colors.join(',')})`;
}

/**
 * The ellipse a gradient along a path ends on, in parts of the painted box, whose width is `aspect`
 * times its height. As Word draws it, rings are round and reach the farthest corner. The sides of a
 * box are drawn as the ellipse that touches them.
 */
export function wordArtGradientRadii(
	{ x, y, circle }: NonNullable<WordArtGradientPaint['center']>,
	aspect: number,
): { rx: number; ry: number } {
	const [rx, ry] = [Math.max(x, 1 - x), Math.max(y, 1 - y)];
	if (!circle) return { rx, ry };
	const radius = Math.hypot(rx * aspect, ry);
	return { rx: radius / aspect, ry: radius };
}

/**
 * The ends of a gradient along a line, in parts of the painted box, whose width is `aspect` times its
 * height. As Word draws it, the angle is that of the page and the outer stops are at two corners.
 */
export function wordArtGradientLine(
	angle: number,
	aspect: number,
): [x1: number, y1: number, x2: number, y2: number] {
	const turn = (angle / 10800000) * Math.PI;
	const [x, y] = [Math.cos(turn) * aspect, Math.sin(turn)];
	const half = (Math.abs(x) + Math.abs(y)) / (x * x + y * y || 1) / 2;
	const at = (value: number) => Math.round((0.5 + value * half) * 1e6) / 1e6 + 0;
	return [at(-x), at(-y), at(x), at(y)];
}

export interface GradientPaintSource {
	/** `RRGGBB`; of a theme colour, what it was in the theme at hand, for callers that know none. */
	fill: string;
	/** The solid fill when it is more than `fill`: a theme colour, with its changes. */
	fillColor?: DrawingColor;
	gradient?: WordArtGradient;
}

/** The style's stops, including those of the two-colour form; one stop and no angle when solid. */
export function wordArtGradientStops(
	style: GradientPaintSource,
): WordArtGradientPath & { angle?: number; stops: WordArtGradientStop[] } {
	const gradient = normalizeWordArtGradient(style.gradient);
	const stop = (position: number, rgb: string) => ({ position, color: wordArtSrgb(rgb) });
	const from = stop(0, wordArtRgb(style.fill) ?? '26374A');
	const solid = !gradient && normalizeWordArtColor(style.fillColor);
	if (solid) return { stops: [{ position: 0, color: solid }] };
	if (!gradient) return { stops: [from] };
	const { end, ...rest } = gradient;
	return { ...rest, stops: gradient.stops ?? [from, stop(100000, end)] };
}

/** The gradient of a paint with all its stops, so that it says everything without the fill. */
export const wholeGradient = (
	paint: GradientPaintSource | undefined,
): WordArtGradient | undefined =>
	paint?.gradient && { ...paint.gradient, stops: wordArtGradientStops(paint).stops };

/** The gradient's colours and offsets; resolve theme colours before (`resolveWordArtTheme`). */
export function wordArtGradientPaint(style: GradientPaintSource): WordArtGradientPaint | undefined {
	const { angle, stops, path, focus = [0, 0, 100000, 100000] } = wordArtGradientStops(style);
	if (angle === undefined) return undefined;
	/** The middle of the focus, from the two sides it lies between. */
	const middle = (before: number, after: number) =>
		Math.min(Math.max((before + 100000 - after) / 200000, 0), 1);
	const center = path && {
		x: middle(focus[0], focus[2]),
		y: middle(focus[1], focus[3]),
		circle: path === 'circle',
	};
	return {
		angle,
		stops: stops.map(({ position, color }) => {
			const opacity = wordArtOpacity(color);
			const paint = { offset: position / 100000, color: plainWordArtColor(color) };
			return opacity < 1 ? { ...paint, opacity } : paint;
		}),
		...(center && { center }),
	};
}
