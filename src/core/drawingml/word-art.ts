import { NS, first, type XmlElement } from '../xml/index';
import { parseDrawingTextWarp } from './read-text-body';
import type { DrawingTextWarp } from './text-model';
import {
	normalizeWordArtColor,
	wordArtAttribute,
	wordArtRgb,
	type GradientPaintSource,
} from './word-art-gradient';

export {
	normalizeWordArtColor,
	normalizeWordArtGradient,
	readWordArtFill,
	wordArtRgb,
	type WordArtGradient,
	type WordArtGradientStop,
} from './word-art-gradient';

/** Glow effect on WordArt text (`w14:glow` / `a:glow`). */
export interface WordArtGlow {
	/** OOXML sRGB hex (`RRGGBB`). */
	color: string;
	/** Glow radius in EMU (`rad`). */
	radiusEmu: number;
	/** Opacity in OOXML 1/100000 units (default 40000). */
	opacity?: number;
}

/** Reflection effect on WordArt text (`w14:reflection` / `a:reflection`). */
export interface WordArtReflection {
	/** Blur radius in EMU (`blurRad`). */
	blurRadiusEmu?: number;
	/** Starting opacity in 1/100000 units (`stA`, default 50000). */
	startOpacity?: number;
	/** Ending opacity in 1/100000 units (`endA`, default 0). */
	endOpacity?: number;
	/** Distance below text in EMU (`dist`, default 0). */
	distanceEmu?: number;
	/** Vertical scale percentage in 1/100000 units (`sy`, default -100000). */
	scaleY?: number;
}

/**
 * Text effects shared by editable WordArt in Word and Excel. Colors are OOXML sRGB, except those of
 * the fill (`fillColor`) and of a gradient's stops, which can be theme colors.
 */
export interface WordArtStyle extends GradientPaintSource {
	outline?: string;
	shadow?: string;
	glow?: WordArtGlow;
	reflection?: WordArtReflection;
	warp?: DrawingTextWarp;
}

export interface WordArtText {
	text: string;
	style: WordArtStyle;
}

export const WORD_ART_FONT = 'Arial';
export const WORD_ART_SIZE_PT = 30;
export const WORD_ART_OUTLINE_EMU = 12700;
export const WORD_ART_SHADOW = { blurRad: 25400, dist: 38100, dir: 2700000, opacity: 55000 };

export function wordArtPaintEquals(a: WordArtStyle, b: WordArtStyle): boolean {
	const paint = (style: WordArtStyle) => {
		const { fill, outline, shadow, gradient: g, glow, reflection } = style;
		const solid = !g && normalizeWordArtColor(style.fillColor);
		// The fill of a theme colour is a stand-in, which each reader may take from another theme.
		const colors = [solid || fill, outline, shadow, g?.end, g?.angle, g?.stops, g?.path, g?.focus];
		return JSON.stringify([...colors, glow, reflection]);
	};
	return paint(a) === paint(b);
}

export function readWordArtWarp(body: XmlElement | undefined): DrawingTextWarp | undefined {
	const warp = parseDrawingTextWarp(first(body, 'prstTxWarp', NS.a));
	return warp?.preset === 'textNoShape' ? undefined : warp;
}

/** Reads a `w14:glow` or `a:glow` element. */
export function readWordArtGlow(
	node: XmlElement | undefined,
	namespace: string,
): WordArtGlow | undefined {
	const attr = wordArtAttribute(namespace);
	const rad = Number(attr(node, 'rad'));
	const rgb = first(node, 'srgbClr', namespace);
	const color = wordArtRgb(attr(rgb, 'val'));
	if (!color || !Number.isFinite(rad) || rad <= 0) return undefined;
	const opacity = Number(attr(first(rgb, 'alpha', namespace), 'val'));
	return { color, radiusEmu: rad, ...(opacity >= 0 && opacity < Infinity && { opacity }) };
}

/** The attribute each part of a reflection is kept in. */
export const WORD_ART_REFLECTION_ATTRIBUTES = [
	['blurRadiusEmu', 'blurRad'],
	['startOpacity', 'stA'],
	['endOpacity', 'endA'],
	['distanceEmu', 'dist'],
	['scaleY', 'sy'],
] as const satisfies readonly (readonly [keyof WordArtReflection, string])[];

/** Reads a `w14:reflection` or `a:reflection` element. */
export function readWordArtReflection(
	node: XmlElement | undefined,
	namespace: string,
): WordArtReflection | undefined {
	if (!node) return undefined;
	const result: WordArtReflection = {};
	for (const [key, name] of WORD_ART_REFLECTION_ATTRIBUTES) {
		const value = Number(wordArtAttribute(namespace)(node, name));
		if (Number.isFinite(value)) result[key] = value;
	}
	return result;
}
