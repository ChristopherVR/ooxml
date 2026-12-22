/**
 * WordArt's linear gradient: its stops, each an sRGB or theme colour at a position, read from
 * DrawingML (`a:gradFill`) and Word 2010 (`w14:gradFill`). `word-art-gradient-paint.ts` resolves it
 * for painting and `word-art-write.ts` writes it, so a loader takes neither.
 * A plain two-colour gradient keeps the short form (`fill` to `end`); anything else lists `stops`,
 * and `fill` and `end` are then its first and last colours, for callers that show one colour.
 */
import { NS, elements, first, type XmlElement } from '../xml/index';
import { hexToRgbChannels, toHex } from '../color/color-primitives';
import { applyDrawingColorTransformList } from './color-transforms';
import type { DrawingColorTheme } from './drawing-color';
import { sortGradientStops } from './gradient-stop-edit';
import { OFFICE_COLORS } from './office-theme-colors';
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
const MAX_TRANSFORMS = 8;
/** Every theme colour name with its place among the Office theme's colours. */
const SCHEME: Readonly<Record<string, number>> = {
	...{ bg1: 0, lt1: 0, tx1: 1, dk1: 1, bg2: 2, lt2: 2, tx2: 3, dk2: 3, hlink: 10, folHlink: 11 },
	...Object.fromEntries([1, 2, 3, 4, 5, 6].map((n) => [`accent${n}`, n + 3])),
};
/** The colour changes both namespaces define with a `val`; opacity is not editable here. */
const TRANSFORMS = new Set('tint shade hueMod sat satOff satMod lum lumOff lumMod'.split(' '));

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

/** A stop's colour as `RRGGBB`: in `theme`, or in the Office theme for a name it lacks. */
export function wordArtColorRgb(color: DrawingColor, theme?: DrawingColorTheme): string {
	const { kind, value, transforms } = color;
	let base: string | undefined = value;
	if (kind === 'scheme') {
		const place = Object.hasOwn(SCHEME, value) ? SCHEME[value] : undefined;
		base = place === undefined ? undefined : (theme?.scheme(value) ?? OFFICE_COLORS[place]);
	}
	const rgb = hexToRgbChannels(base ?? '');
	if (!rgb) return '000000';
	const { r, g, b } = applyDrawingColorTransformList(rgb, transforms);
	return [r, g, b].map(toHex).join('').toUpperCase();
}

function normalizeColor(color: DrawingColor | undefined): DrawingColor | undefined {
	if (!color || !Array.isArray(color.transforms) || color.transforms.length > MAX_TRANSFORMS)
		return undefined;
	const transforms = color.transforms.map(({ name, value }) => ({ name, value }));
	if (transforms.some((item) => !TRANSFORMS.has(item.name) || !/^-?\d{1,9}$/.test(item.value)))
		return undefined;
	const value =
		color.kind === 'srgb'
			? wordArtRgb(color.value)
			: color.kind === 'scheme' && Object.hasOwn(SCHEME, color.value)
				? color.value
				: undefined;
	return value ? { kind: color.kind, value, transforms } : undefined;
}

function normalizeStops(
	stops: readonly WordArtGradientStop[] | undefined,
): WordArtGradientStop[] | undefined {
	if (!Array.isArray(stops) || stops.length < 2 || stops.length > MAX_WORD_ART_GRADIENT_STOPS)
		return undefined;
	const result: WordArtGradientStop[] = [];
	for (const stop of stops) {
		const color = normalizeColor(stop?.color);
		const position = stop?.position;
		if (!color || !Number.isInteger(position) || position < 0 || position > 100000)
			return undefined;
		result.push({ position, color });
	}
	return sortGradientStops(result);
}

/** A valid gradient, or `undefined`. A bad stop list makes the whole gradient invalid. */
export function normalizeWordArtGradient(
	gradient: WordArtGradient | undefined,
): WordArtGradient | undefined {
	const end = wordArtRgb(gradient?.end);
	const angle = gradient?.angle;
	if (
		!end ||
		typeof angle !== 'number' ||
		!Number.isInteger(angle) ||
		angle < 0 ||
		angle >= 21600000
	)
		return undefined;
	if (gradient?.stops === undefined) return { end, angle };
	const stops = normalizeStops(gradient.stops);
	return stops ? { end, angle, stops } : undefined;
}

/** The fill and gradient of a stop list, in the short form when that says the same. */
export function wordArtGradientFrom(
	stops: readonly WordArtGradientStop[],
	angle: number,
	theme?: DrawingColorTheme,
): { fill: string; gradient: WordArtGradient } | undefined {
	const sorted = normalizeStops(stops);
	const from = sorted?.[0];
	const to = sorted?.[sorted.length - 1];
	if (!sorted || !from || !to) return undefined;
	const plain = (stop: WordArtGradientStop) =>
		stop.color.kind === 'srgb' && stop.color.transforms.length === 0;
	const short =
		sorted.length === 2 &&
		from.position === 0 &&
		to.position === 100000 &&
		plain(from) &&
		plain(to);
	const gradient = normalizeWordArtGradient({
		end: wordArtColorRgb(to.color, theme),
		angle,
		...(short ? {} : { stops: sorted }),
	});
	return gradient && { fill: wordArtColorRgb(from.color, theme), gradient };
}

/** Reads attributes of `namespace`: DrawingML's are unqualified, Word 2010's are not. */
export const wordArtAttribute =
	(namespace: string) =>
	(node: XmlElement | undefined, name: string): string | undefined =>
		(namespace === NS.a ? node?.getAttribute(name) : node?.getAttributeNS(namespace, name)) ||
		undefined;

function readColor(parent: XmlElement | undefined, namespace: string): DrawingColor | undefined {
	const attr = wordArtAttribute(namespace);
	const nodes = parent ? elements(parent) : [];
	const node = nodes[0];
	if (nodes.length !== 1 || !node || node.namespaceURI !== namespace) return undefined;
	const kind =
		node.localName === 'srgbClr' ? 'srgb' : node.localName === 'schemeClr' ? 'scheme' : undefined;
	if (!kind) return undefined;
	const children = elements(node);
	if (children.some((child) => child.namespaceURI !== namespace)) return undefined;
	return normalizeColor({
		kind,
		value: attr(node, 'val') ?? '',
		transforms: children.map((child) => ({
			name: child.localName,
			value: attr(child, 'val') ?? '',
		})),
	});
}

/**
 * Reads solid sRGB and linear gradient text fills in DrawingML or Word 2010. A gradient with a
 * colour or opacity this editor cannot write back, or along a path, gives `undefined`, so the
 * caller keeps the source markup.
 */
export function readWordArtFill(
	parent: XmlElement | undefined,
	namespace: string,
): { fill: string; gradient?: WordArtGradient } | undefined {
	const attr = wordArtAttribute(namespace);
	const node = first(parent, 'gradFill', namespace);
	if (!node) {
		const color = readColor(first(parent, 'solidFill', namespace), namespace);
		return color?.kind === 'srgb' && color.transforms.length === 0
			? { fill: color.value }
			: undefined;
	}
	const list = first(node, 'gsLst', namespace);
	const items = list ? elements(list) : [];
	if (items.length > MAX_WORD_ART_GRADIENT_STOPS) return undefined;
	const stops: WordArtGradientStop[] = [];
	for (const item of items) {
		const color = readColor(item, namespace);
		const position = attr(item, 'pos');
		if (!color || !position || !/^\d{1,6}$/.test(position)) return undefined;
		stops.push({ position: Number(position), color });
	}
	const angle = attr(first(node, 'lin', namespace), 'ang');
	return angle ? wordArtGradientFrom(stops, Number(angle)) : undefined;
}
