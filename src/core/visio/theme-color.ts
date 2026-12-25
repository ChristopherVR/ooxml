import { parseDrawingColor, resolveDrawingColor, type DrawingColor } from '../drawingml/index';
import { elements } from '../xml/index';

export const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const THEME_NS = 'http://schemas.microsoft.com/office/visio/2012/theme';
export const themeChildren = (node: Element | undefined, name: string, ns = DRAWING_NS) =>
	(node ? elements(node) : []).filter(
		(item) => item.namespaceURI === ns && item.localName === name,
	);
export const themeChild = (node: Element | undefined, name: string, ns = DRAWING_NS) =>
	themeChildren(node, name, ns)[0];
export function extension(node: Element | undefined, name: string): Element | undefined {
	return themeChildren(themeChild(node, 'extLst'), 'ext').flatMap((ext) =>
		themeChildren(ext, name, THEME_NS),
	)[0];
}
/** A saved integer of one to six ASCII digits; anything else is undefined. */
export function integer(value: string | null | undefined): number | undefined {
	if (!value || value.length > 6) return undefined;
	let result = 0;
	for (let index = 0; index < value.length; index++) {
		const digit = value.charCodeAt(index) - 48;
		if (digit < 0 || digit > 9) return undefined;
		result = result * 10 + digit;
	}
	return result;
}
export function colorChoice(node: Element | undefined): Element | undefined {
	const choices = (node ? elements(node) : []).filter((item) => item.namespaceURI === DRAWING_NS);
	return choices.length === 1 ? choices[0] : undefined;
}

/** A saved DrawingML colour element, or one the shared `drawingml` reader already parsed. */
export type ThemeColorSource = Element | DrawingColor;

const isParsed = (source: ThemeColorSource): source is DrawingColor =>
	typeof (source as Partial<DrawingColor>).kind === 'string';

/** Visio's namespace guard over the shared colour reader: the colour and its transforms are `a:`. */
function visioColor(source: ThemeColorSource | undefined): DrawingColor | undefined {
	if (!source) return undefined;
	if (isParsed(source)) return source;
	if (source.namespaceURI !== DRAWING_NS) return undefined;
	if (elements(source).some((transform) => transform.namespaceURI !== DRAWING_NS)) return undefined;
	return parseDrawingColor(source);
}
/** The single `a:` colour of `node` (with only `a:` transforms), read by the shared reader. */
export function parsedColorChoice(node: Element | undefined): DrawingColor | undefined {
	return visioColor(colorChoice(node));
}

type ColorMap = ReadonlyMap<string, ThemeColorSource>;
/** The colour map of a drawing or format without one; always the same, so that results are kept. */
export const NO_COLORS: ColorMap = new Map();
/**
 * `read`, run once for each format, colour map and base colour. Every shape of a drawing shares the
 * formats of its theme, so that a long one must not be walked again for each of them.
 */
export function perFormat<T>(
	read: (format: Element, colors: ColorMap, base: string | undefined) => T,
): (format: Element, colors: ColorMap, base: string | undefined) => T {
	const formats = new WeakMap<Element, WeakMap<ColorMap, Map<string | undefined, T>>>();
	return (format, colors, base) => {
		let byColors = formats.get(format);
		if (!byColors) formats.set(format, (byColors = new WeakMap()));
		let byBase = byColors.get(colors);
		if (!byBase) byColors.set(colors, (byBase = new Map()));
		if (!byBase.has(base)) byBase.set(base, read(format, colors, base));
		return byBase.get(base)!;
	};
}

/**
 * The transforms the shared resolver applies exactly as Visio 16 does, in any order. MS-VSDX
 * 2.3.4.2.22 declares hueMod unused, but Visio applies it. `gray` and `inv` differ and stay out.
 */
const SUPPORTED_TRANSFORMS = new Set([
	'shade',
	'tint',
	'alpha',
	'lumMod',
	'lumOff',
	'satMod',
	'satOff',
	'hueMod',
	'hueOff',
]);
/** A percentage or an angle in DrawingML's integer units, possibly negative or above 100%. */
const TRANSFORM_VALUE = /^-?\d{1,8}$/;

export interface DrawingPaint {
	color: string;
	opacity: number;
}

/**
 * What each colour source resolves to against one colour map, by placeholder colour. Theme
 * colours and formats are shared by every shape of a drawing, so a read resolves each once.
 */
const paints = new WeakMap<object, WeakMap<object, Map<string, DrawingPaint | null>>>();

/**
 * Bounded DrawingML color choices; unsupported transforms never silently disappear. The colour is
 * read and its transforms applied in document order by `drawingml`; this guard keeps Visio's
 * limits: srgb, saved system and scheme colours only, at most 32 transforms with integer values,
 * and scheme references at most 8 deep.
 */
export function drawingPaint(
	node: ThemeColorSource | undefined,
	colors: ReadonlyMap<string, ThemeColorSource>,
	placeholder?: string,
): DrawingPaint | undefined {
	if (!node) return undefined;
	let byNode = paints.get(colors);
	if (!byNode) paints.set(colors, (byNode = new WeakMap()));
	let byPlaceholder = byNode.get(node);
	if (!byPlaceholder) byNode.set(node, (byPlaceholder = new Map()));
	const key = placeholder ?? '';
	let paint = byPlaceholder.get(key);
	if (paint === undefined)
		byPlaceholder.set(key, (paint = resolvePaint(node, colors, placeholder, 0) ?? null));
	return paint ? { ...paint } : undefined;
}

function resolvePaint(
	node: ThemeColorSource | undefined,
	colors: ReadonlyMap<string, ThemeColorSource>,
	placeholder: string | undefined,
	depth: number,
): DrawingPaint | undefined {
	if (depth > 8) return undefined;
	const color = visioColor(node);
	if (!color || color.transforms.length > 32) return undefined;
	const { transforms } = color;
	if (
		transforms.some(
			(transform) =>
				!SUPPORTED_TRANSFORMS.has(transform.name) || !TRANSFORM_VALUE.test(transform.value ?? ''),
		)
	)
		return undefined;
	let rgb: string | undefined;
	let inherited: DrawingPaint | undefined;
	if (color.kind === 'srgb') rgb = color.value;
	else if (color.kind === 'system') rgb = color.fallback;
	else if (color.kind === 'scheme') {
		if (color.value === 'phClr') rgb = placeholder;
		else {
			inherited = resolvePaint(colors.get(color.value), colors, placeholder, depth + 1);
			rgb = inherited?.color;
		}
	}
	if (!rgb || !/^#?[\da-f]{6}$/i.test(rgb)) return undefined;
	const resolved = resolveDrawingColor(
		{ kind: 'srgb', value: rgb.replace(/^#/, ''), transforms },
		undefined,
		{ transformOrder: 'document', clampEachTransform: true },
	);
	if (!resolved) return undefined;
	return {
		opacity: transforms.some((transform) => transform.name === 'alpha')
			? resolved.alpha
			: (inherited?.opacity ?? 1),
		color: resolved.hex.toLowerCase(),
	};
}
/** Flat colors cannot represent partial alpha, so leave those unresolved. */
export function drawingColor(
	node: ThemeColorSource | undefined,
	colors: ReadonlyMap<string, ThemeColorSource>,
	placeholder?: string,
): string | undefined {
	const paint = drawingPaint(node, colors, placeholder);
	return paint?.opacity === 1 ? paint.color : undefined;
}
