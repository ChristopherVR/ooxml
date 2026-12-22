/**
 * WordArt's linear gradient: its stops, each an sRGB or theme colour at a position, read from and
 * written to DrawingML (`a:gradFill`) and Word 2010 (`w14:gradFill`), and resolved for painting.
 * A plain two-colour gradient keeps the short form (`fill` to `end`); anything else lists `stops`,
 * and `fill` and `end` are then its first and last colours, for callers that show one colour.
 */
import { NS, elements, first, type XmlDocument, type XmlElement } from '../xml/index';
import { resolveDrawingColor, type DrawingColorTheme } from './drawing-color';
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

/** A gradient ready to paint: sRGB `RRGGBB` colours at offsets from 0 to 1. */
export interface WordArtGradientPaint {
	angle: number;
	stops: { offset: number; color: string }[];
}

interface GradientPaintSource {
	fill: string;
	gradient?: WordArtGradient;
}

export const MAX_WORD_ART_GRADIENT_STOPS = 32;
const MAX_TRANSFORMS = 8;
const SCHEME_NAMES = new Set([
	'bg1',
	'tx1',
	'bg2',
	'tx2',
	'accent1',
	'accent2',
	'accent3',
	'accent4',
	'accent5',
	'accent6',
	'hlink',
	'folHlink',
	'dk1',
	'lt1',
	'dk2',
	'lt2',
]);
/** The colour changes both namespaces define with a `val`; opacity is not editable here. */
const TRANSFORMS = new Set([
	'tint',
	'shade',
	'hueMod',
	'sat',
	'satOff',
	'satMod',
	'lum',
	'lumOff',
	'lumMod',
]);

const OFFICE_SCHEME: Record<string, string> = {
	bg1: OFFICE_COLORS[0],
	lt1: OFFICE_COLORS[0],
	tx1: OFFICE_COLORS[1],
	dk1: OFFICE_COLORS[1],
	bg2: OFFICE_COLORS[2],
	lt2: OFFICE_COLORS[2],
	tx2: OFFICE_COLORS[3],
	dk2: OFFICE_COLORS[3],
	accent1: OFFICE_COLORS[4],
	accent2: OFFICE_COLORS[5],
	accent3: OFFICE_COLORS[6],
	accent4: OFFICE_COLORS[7],
	accent5: OFFICE_COLORS[8],
	accent6: OFFICE_COLORS[9],
	hlink: OFFICE_COLORS[10],
	folHlink: OFFICE_COLORS[11],
};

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
	const resolved = resolveDrawingColor(color, {
		scheme: (name) => {
			const fallback = Object.hasOwn(OFFICE_SCHEME, name) ? OFFICE_SCHEME[name] : undefined;
			return theme?.scheme(name) ?? (fallback && `#${fallback}`);
		},
	});
	return wordArtRgb(resolved?.hex.replace(/^#/, '')) ?? '000000';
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
			: color.kind === 'scheme' && SCHEME_NAMES.has(color.value)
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

/** The style's stops, including those of the two-colour form. */
export function wordArtGradientStops(style: GradientPaintSource): WordArtGradientStop[] {
	const gradient = normalizeWordArtGradient(style.gradient);
	const fill = wordArtRgb(style.fill) ?? '26374A';
	if (!gradient) return [{ position: 0, color: wordArtSrgb(fill) }];
	return (
		gradient.stops ?? [
			{ position: 0, color: wordArtSrgb(fill) },
			{ position: 100000, color: wordArtSrgb(gradient.end) },
		]
	);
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

/**
 * The style with its gradient's theme colours replaced by what they are in `theme`, for painters
 * that know no theme. Never saved: the document keeps the theme references.
 */
export function resolveWordArtTheme<T extends GradientPaintSource>(
	style: T,
	theme: DrawingColorTheme | undefined,
): T {
	const gradient = normalizeWordArtGradient(style.gradient);
	if (!gradient?.stops?.some((stop) => stop.color.kind !== 'srgb')) return style;
	const stops = gradient.stops.map(({ position, color }) => ({
		position,
		color: wordArtSrgb(wordArtColorRgb(color, theme)),
	}));
	return { ...style, ...wordArtGradientFrom(stops, gradient.angle) };
}

/** The gradient's colours and offsets; theme colours are the Office theme's (`resolveWordArtTheme`). */
export function wordArtGradientPaint(style: GradientPaintSource): WordArtGradientPaint | undefined {
	const gradient = normalizeWordArtGradient(style.gradient);
	if (!gradient) return undefined;
	return {
		angle: gradient.angle,
		stops: wordArtGradientStops(style).map((stop) => ({
			offset: stop.position / 100000,
			color: wordArtColorRgb(stop.color),
		})),
	};
}

const reader =
	(namespace: string) =>
	(node: XmlElement | undefined, name: string): string | null | undefined =>
		namespace === NS.a ? node?.getAttribute(name) : node?.getAttributeNS(namespace, name);

function readColor(parent: XmlElement | undefined, namespace: string): DrawingColor | undefined {
	const attr = reader(namespace);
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
	const attr = reader(namespace);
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

export function wordArtFillElement(
	doc: XmlDocument,
	style: GradientPaintSource,
	namespace: string,
	prefix: 'a' | 'w14',
): XmlElement {
	const make = (name: string, attrs: Record<string, string> = {}) => {
		const node = doc.createElementNS(namespace, `${prefix}:${name}`);
		for (const [key, value] of Object.entries(attrs)) {
			if (prefix === 'a') node.setAttribute(key, value);
			else node.setAttributeNS(namespace, `${prefix}:${key}`, value);
		}
		return node;
	};
	const paint = (color: DrawingColor) => {
		const node = make(color.kind === 'scheme' ? 'schemeClr' : 'srgbClr', { val: color.value });
		for (const { name, value } of color.transforms) node.appendChild(make(name, { val: value }));
		return node;
	};
	const gradient = normalizeWordArtGradient(style.gradient);
	const stops = wordArtGradientStops(style);
	if (!gradient) {
		const solid = make('solidFill');
		solid.appendChild(paint(stops[0]!.color));
		return solid;
	}
	const result = make('gradFill');
	const list = make('gsLst');
	for (const { position, color } of stops) {
		const stop = make('gs', { pos: String(position) });
		stop.appendChild(paint(color));
		list.appendChild(stop);
	}
	result.appendChild(list);
	result.appendChild(make('lin', { ang: String(gradient.angle), scaled: '0' }));
	return result;
}
