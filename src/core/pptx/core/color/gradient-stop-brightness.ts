/**
 * The Brightness of a gradient stop, as the Format Shape pane's stop slider
 * shows and edits it: a `lumMod`/`lumOff` pair on the stop colour ("Lighter
 * N%" is `lumMod = 1 - N`, `lumOff = N`; "Darker N%" is `lumMod = 1 - N`), the
 * same rule the theme palette and `drawingColorBrightness` use.
 *
 * A stop keeps painting its resolved `color`; the brightness lives on the
 * colour that saves: the typed theme ref of a theme stop, or the stop's colour
 * XML (`originalColorXml`, a base `a:srgbClr` or `a:schemeClr` with the pair),
 * which the gradient writer re-emits while it still resolves to `color`.
 *
 * @module color/gradient-stop-brightness
 */
import {
	hexToRgbChannels,
	hslToRgb,
	normalizeHexColor,
	rgbToHsl,
	toHex,
} from '../../../color/color-primitives';
import { drawingColorBrightness } from '../../../drawingml/drawing-color-brightness';
import type { DrawingColor } from '../../../drawingml/types';
import type { PptxThemeColorRef, ShapeStyle, XmlObject } from '../types';
import { applyDrawingColorTransforms, objectDrawingColor } from './color-transforms';
import { resolveThemeColorRef } from './theme-color-ref';

/** One stop of a shape's gradient fill. */
export type PptxGradientStop = NonNullable<ShapeStyle['fillGradientStops']>[number];

const COLOR_KINDS: ReadonlyArray<readonly [string, DrawingColor['kind']]> = [
	['a:srgbClr', 'srgb'],
	['a:schemeClr', 'scheme'],
	['a:scrgbClr', 'scrgb'],
	['a:sysClr', 'system'],
	['a:prstClr', 'preset'],
	['a:hslClr', 'hsl'],
];

/** The colour element of a stop's preserved XML: its key, node and kind. */
function colorElement(
	xml: XmlObject | undefined,
): { key: string; node: XmlObject; kind: DrawingColor['kind'] } | undefined {
	for (const [key, kind] of COLOR_KINDS) {
		const node = xml?.[key];
		if (node && typeof node === 'object' && !Array.isArray(node)) {
			return { key, node: node as XmlObject, kind };
		}
	}
	return undefined;
}

/** The brightness (-100..100) a `lumMod`/`lumOff` pair expresses, or `undefined` when it is not one. */
function pairBrightness(
	lumMod: number | undefined,
	lumOff: number | undefined,
): number | undefined {
	return drawingColorBrightness({
		kind: 'srgb',
		value: '000000',
		transforms: [
			...(lumMod !== undefined
				? [{ name: 'lumMod', value: String(Math.round(lumMod * 100000)) }]
				: []),
			...(lumOff !== undefined
				? [{ name: 'lumOff', value: String(Math.round(lumOff * 100000)) }]
				: []),
		],
	});
}

/**
 * The stop's brightness in percent (-100..100): 0 for a colour without a
 * luminance pair, and also 0 for a luminance expression the slider cannot
 * show (it then edits from 0, replacing the pair).
 */
export function gradientStopBrightness(stop: PptxGradientStop): number {
	if (stop.colorRef) {
		if (stop.colorRef.tint !== undefined || stop.colorRef.shade !== undefined) {
			return 0;
		}
		return pairBrightness(stop.colorRef.lumMod, stop.colorRef.lumOff) ?? 0;
	}
	const element = colorElement(stop.originalColorXml);
	return element
		? (drawingColorBrightness(objectDrawingColor(element.kind, element.node)) ?? 0)
		: 0;
}

/** The `lumMod`/`lumOff` pair of `percent`, as fractions. */
function brightnessPair(percent: number): { lumMod?: number; lumOff?: number } {
	if (percent === 0) {
		return {};
	}
	const lumMod = Math.round((100 - Math.abs(percent)) * 1000) / 100000;
	return percent > 0 ? { lumMod, lumOff: Math.round(percent * 1000) / 100000 } : { lumMod };
}

/**
 * The base colour behind a painted `hex` whose brightness is `percent`: the
 * luminance pair undone in HSL. Exact up to rounding while the pair keeps some
 * of the base (|percent| < 100).
 */
function undoBrightness(hex: string, percent: number): string {
	const rgb = hexToRgbChannels(normalizeHexColor(hex));
	if (!rgb || percent === 0 || Math.abs(percent) >= 100) {
		return normalizeHexColor(hex).toLowerCase();
	}
	const { lumMod = 1, lumOff = 0 } = brightnessPair(percent);
	const hsl = rgbToHsl(rgb.r, rgb.g, rgb.b);
	const l = Math.max(0, Math.min(1, (hsl.l - lumOff) / lumMod));
	const out = hslToRgb(hsl.h, hsl.s, l);
	return `#${toHex(out.r)}${toHex(out.g)}${toHex(out.b)}`.toLowerCase();
}

/** `node` with its luminance pair replaced by `pair`, the pair before any alpha. */
function withPair(node: XmlObject, pair: { lumMod?: number; lumOff?: number }): XmlObject {
	const next: XmlObject = {};
	const alphaKeys: string[] = [];
	for (const [key, value] of Object.entries(node)) {
		if (key === 'a:lumMod' || key === 'a:lumOff') continue;
		if (key.startsWith('a:alpha')) {
			alphaKeys.push(key);
			continue;
		}
		next[key] = value;
	}
	if (pair.lumMod !== undefined)
		next['a:lumMod'] = { '@_val': String(Math.round(pair.lumMod * 100000)) };
	if (pair.lumOff !== undefined)
		next['a:lumOff'] = { '@_val': String(Math.round(pair.lumOff * 100000)) };
	for (const key of alphaKeys) next[key] = node[key];
	return next;
}

/** A one-element colour choice, `{ [key]: node }`. */
function colorXml(key: string, node: XmlObject): XmlObject {
	const xml: XmlObject = {};
	xml[key] = node;
	return xml;
}

/**
 * The stop with brightness `percent` (clamped to -100..100): a theme stop
 * changes its ref's pair (resolved through `themeColorMap` when given), any
 * other stop writes its base colour with the pair. Opacity and position are
 * kept.
 */
export function withGradientStopBrightness(
	stop: PptxGradientStop,
	percent: number,
	themeColorMap?: Readonly<Record<string, string>>,
): PptxGradientStop {
	const value = Math.max(-100, Math.min(100, Math.round(percent)));
	const pair = brightnessPair(value);
	const current = gradientStopBrightness(stop);
	const { originalColorXml: _xml, colorRef: _ref, ...rest } = stop;

	if (stop.colorRef) {
		const { lumMod: _mod, lumOff: _off, ...base } = stop.colorRef;
		const ref: PptxThemeColorRef = { ...base, ...pair };
		const color =
			resolveThemeColorRef(ref, themeColorMap) ??
			applyPairTo(undoBrightness(stop.color, current), pair);
		return { ...rest, color, colorRef: ref };
	}

	const element = colorElement(stop.originalColorXml);
	if (element?.kind === 'srgb') {
		const node = withPair(element.node, pair);
		return {
			...rest,
			color: applyDrawingColorTransforms(`#${String(node['@_val'])}`, node).toLowerCase(),
			originalColorXml: colorXml(element.key, node),
		};
	}
	const schemeBase =
		element?.kind === 'scheme' ? themeColorMap?.[String(element.node['@_val'])] : undefined;
	if (element && schemeBase) {
		const node = withPair(element.node, pair);
		return {
			...rest,
			color: applyDrawingColorTransforms(normalizeHexColor(schemeBase), node).toLowerCase(),
			originalColorXml: colorXml(element.key, node),
		};
	}

	// A plain colour (or one this cannot rebuild): its base as `a:srgbClr`.
	const base = undoBrightness(stop.color, current);
	const node: XmlObject = withPair({ '@_val': base.slice(1).toUpperCase() }, pair);
	if (typeof stop.opacity === 'number' && Number.isFinite(stop.opacity) && stop.opacity < 1) {
		node['a:alpha'] = { '@_val': String(Math.round(Math.max(0, stop.opacity) * 100000)) };
	}
	return {
		...rest,
		color: applyDrawingColorTransforms(base, node).toLowerCase(),
		originalColorXml: { 'a:srgbClr': node },
	};
}

function applyPairTo(base: string, pair: { lumMod?: number; lumOff?: number }): string {
	return applyDrawingColorTransforms(base, withPair({}, pair)).toLowerCase();
}
