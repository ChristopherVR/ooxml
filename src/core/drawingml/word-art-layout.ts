/**
 * Where WordArt's lines go and how they are painted, as `renderWordArtSvg` draws them: one font
 * size fitted to the box, each line centred on its warp path (or on a straight baseline), the
 * fill or gradient, the outline and the outer shadow. Shared by the SVG preview and
 * the PDF export, so both place the text the same way. DOM-free.
 */
import { clampUnitInterval } from '../color/color-primitives';
import { EMU_PER_PIXEL } from '../units/constants';
import { buildWarpPath, WARP_PATH_GENERATORS } from './text-warp-path';
import { WORD_ART_OUTLINE_EMU, WORD_ART_SHADOW, wordArtRgb, type WordArtStyle } from './word-art';
import {
	wordArtGradientPaint,
	wordArtOpacity,
	type WordArtGradientPaint,
} from './word-art-gradient';

/** WordArt's outer shadow in pixels: offset, CSS blur radius (twice the deviation) and alpha. */
export interface WordArtShadowGeometry {
	color: string;
	dx: number;
	dy: number;
	blur: number;
	opacity: number;
}

/** WordArt's outer glow in pixels: radius and alpha. */
export interface WordArtGlowGeometry {
	color: string;
	radius: number;
	opacity: number;
}

/** WordArt's reflection in pixels: blur, vertical fade, distance and vertical scale. */
export interface WordArtReflectionGeometry {
	blur: number;
	startOpacity: number;
	endOpacity: number;
	distance: number;
	scaleY: number;
}

/** A length in EMU as pixels at `scale`. */
const px = (emu: number, scale: number) => (emu / EMU_PER_PIXEL) * scale;
/** A value in 1/100000 units as a part of 1. */
const part = (value: number) => clampUnitInterval(value / 100000);

export function wordArtGlowGeometry(
	style: WordArtStyle,
	scale = 1,
): WordArtGlowGeometry | undefined {
	const glow = style.glow;
	const color = glow && wordArtRgb(glow.color);
	if (!glow || !color || !(glow.radiusEmu > 0)) return undefined;
	return {
		color,
		radius: px(glow.radiusEmu, scale),
		opacity: part(glow.opacity ?? 40000),
	};
}

export function wordArtReflectionGeometry(
	style: WordArtStyle,
	scale = 1,
): WordArtReflectionGeometry | undefined {
	const reflection = style.reflection;
	if (!reflection) return undefined;
	return {
		blur: px(reflection.blurRadiusEmu ?? 0, scale),
		startOpacity: part(reflection.startOpacity ?? 50000),
		endOpacity: part(reflection.endOpacity ?? 0),
		distance: px(reflection.distanceEmu ?? 0, scale),
		scaleY: -Math.abs(reflection.scaleY || 100000) / 100000,
	};
}

export function wordArtShadowGeometry(
	style: WordArtStyle,
	scale = 1,
): WordArtShadowGeometry | undefined {
	const color = wordArtRgb(style.shadow);
	if (!color) return undefined;
	const offset = Math.SQRT1_2 * px(WORD_ART_SHADOW.dist, scale);
	return {
		color,
		dx: offset,
		dy: offset,
		blur: px(WORD_ART_SHADOW.blurRad, scale),
		opacity: part(WORD_ART_SHADOW.opacity),
	};
}

/** One line: centred on `path` (offset by `offsetX`, `offsetY`), or at `x` on baseline `y`. */
export type WordArtLayoutLine =
	| { text: string; kind: 'straight'; x: number; y: number }
	| { text: string; kind: 'path'; path: string; offsetX: number; offsetY: number };

export interface WordArtLayout {
	/** The fitted font size in px. */
	size: number;
	/** The warp preset drawn, or `undefined` for straight lines. */
	preset: string | undefined;
	lines: WordArtLayoutLine[];
	/** `RRGGBB`. */
	fill: string;
	/** Of a solid fill, 0 to 1. */
	opacity: number;
	gradient: WordArtGradientPaint | undefined;
	/** About how many times as wide as high the text is, for a gradient of round rings. */
	aspect: number;
	outline: { color: string; width: number } | undefined;
	shadow: WordArtShadowGeometry | undefined;
	glow: WordArtGlowGeometry | undefined;
	reflection: WordArtReflectionGeometry | undefined;
}

export interface WordArtLayoutOptions {
	style: WordArtStyle;
	lines: readonly string[];
	width: number;
	height: number;
	fontPx: number;
	scale?: number;
}

/** The layout of `lines` in a `width` x `height` box; `undefined` when nothing can be drawn. */
export function wordArtLayout(options: WordArtLayoutOptions): WordArtLayout | undefined {
	const { style, lines, width, height, fontPx, scale = 1 } = options;
	if (![width, height, fontPx, scale].every(Number.isFinite)) return undefined;
	if (width <= 0 || height <= 0 || !lines.length) return undefined;
	const preset = style.warp?.preset;
	const usePath = preset !== undefined && Object.hasOwn(WARP_PATH_GENERATORS, preset);
	const adjustment = (name: string) => {
		const formula = style.warp?.guides?.find((guide) => guide.name === name)?.formula;
		const value = /^val\s+(-?\d+)$/u.exec(formula ?? '')?.[1];
		return value === undefined ? undefined : Number(value);
	};
	const longest = lines.reduce((most, text) => Math.max(most, Array.from(text).length), 1);
	const size = Math.min(fontPx, (width - 4) / (longest * 0.61), height / (lines.length + 0.5));
	if (size <= 0) return undefined;
	const gap = size * 1.15;
	const inset = Math.min(width / 5, size * 0.5);
	const outline = wordArtRgb(style.outline);
	return {
		size,
		preset: usePath ? preset : undefined,
		fill: wordArtRgb(style.fill) ?? '26374A',
		opacity: style.gradient ? 1 : wordArtOpacity(style.fillColor),
		gradient: wordArtGradientPaint(style),
		aspect: usePath ? width / height : (longest * 0.61) / (lines.length * 1.15),
		outline: outline ? { color: outline, width: px(WORD_ART_OUTLINE_EMU, scale) } : undefined,
		shadow: wordArtShadowGeometry(style, scale),
		glow: wordArtGlowGeometry(style, scale),
		reflection: wordArtReflectionGeometry(style, scale),
		lines: lines.map((text, index): WordArtLayoutLine => {
			if (!usePath)
				return {
					text,
					kind: 'straight',
					x: width / 2,
					y: height / 2 + size * 0.34 + (index - (lines.length - 1) / 2) * gap,
				};
			const top = size * 0.8;
			const path = buildWarpPath(
				preset,
				width - 2 * inset,
				Math.max(1, height - top - size * 0.26),
				index,
				lines.length,
				adjustment('adj') ?? adjustment('adj1'),
				adjustment('adj2'),
				gap,
			);
			return { text, kind: 'path', path, offsetX: inset, offsetY: top };
		}),
	};
}
