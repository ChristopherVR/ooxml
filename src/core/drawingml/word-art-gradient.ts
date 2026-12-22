/**
 * WordArt's linear gradient: its stops, each an sRGB or theme colour at a position, read from
 * DrawingML (`a:gradFill`) and Word 2010 (`w14:gradFill`). `word-art-theme.ts` resolves its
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

/** Linear gradient with a DrawingML clockwise angle in 1/60000 degrees. */
export interface WordArtGradient {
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
/** The colour changes both namespaces define with a `val`; opacity is not editable here. */
const TRANSFORMS = /^(?:tint|shade|hueMod|sat(?:Off|Mod)?|lum(?:Off|Mod)?)$/;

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

/** A valid gradient, or `undefined`. A bad stop list makes the whole gradient invalid. */
export function normalizeWordArtGradient(
	gradient: WordArtGradient | undefined,
): WordArtGradient | undefined {
	const end = wordArtRgb(gradient?.end);
	if (!gradient || !end || !isAngle(gradient.angle)) return undefined;
	const { angle } = gradient;
	if (gradient.stops === undefined) return { end, angle };
	const stops = normalizeStops(gradient.stops);
	return stops && { end, angle, stops };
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
): { fill: string; gradient: WordArtGradient } | undefined {
	const sorted = normalizeStops(stops);
	if (!sorted || !isAngle(angle)) return undefined;
	const [from, to] = [sorted[0]!, sorted.at(-1)!];
	const short =
		sorted.length === 2 &&
		from.position === 0 &&
		to.position === 100000 &&
		sorted.every(({ color }) => isPlainWordArtColor(color));
	const gradient = { end: rgb(to.color), angle, ...(!short && { stops: sorted }) };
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
	return normalizeWordArtColor(parseDrawingColor(node, wordArtAttribute(namespace)));
}

/**
 * Reads solid and linear gradient text fills in DrawingML or Word 2010. A colour or opacity this
 * editor cannot write back, or a gradient along a path, gives `undefined`, so the caller keeps the
 * source markup. `rgb` gives the fill and end of theme colours.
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
	const angle = attr(first(node, 'lin', namespace), 'ang');
	// `wordArtGradientFrom` refuses the list when a stop has no position or colour.
	return angle
		? wordArtGradientFrom(stops as WordArtGradientStop[], Number(angle), rgb)
		: undefined;
}

/** A gradient ready to paint: sRGB `RRGGBB` colours at offsets from 0 to 1. */
export interface WordArtGradientPaint {
	angle: number;
	stops: { offset: number; color: string }[];
}

export interface GradientPaintSource {
	/** `RRGGBB`; of a theme colour, what it was in the theme at hand, for callers that know none. */
	fill: string;
	/** The solid fill when it is more than `fill`: a theme colour, with its changes. */
	fillColor?: DrawingColor;
	gradient?: WordArtGradient;
}

/** The style's stops, including those of the two-colour form; one stop and no angle when solid. */
export function wordArtGradientStops(style: GradientPaintSource): {
	angle?: number;
	stops: WordArtGradientStop[];
} {
	const gradient = normalizeWordArtGradient(style.gradient);
	const stop = (position: number, rgb: string) => ({ position, color: wordArtSrgb(rgb) });
	const from = stop(0, wordArtRgb(style.fill) ?? '26374A');
	const solid = !gradient && normalizeWordArtColor(style.fillColor);
	if (solid) return { stops: [{ position: 0, color: solid }] };
	return gradient
		? { angle: gradient.angle, stops: gradient.stops ?? [from, stop(100000, gradient.end)] }
		: { stops: [from] };
}

/** The gradient's colours and offsets; resolve theme colours before (`resolveWordArtTheme`). */
export function wordArtGradientPaint(style: GradientPaintSource): WordArtGradientPaint | undefined {
	const { angle, stops } = wordArtGradientStops(style);
	if (angle === undefined) return undefined;
	return {
		angle,
		stops: stops.map(({ position, color }) => ({
			offset: position / 100000,
			color: plainWordArtColor(color),
		})),
	};
}
