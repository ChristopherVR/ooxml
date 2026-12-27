// The outer effects of WordArt in pixels, and its shadow and glow as CSS. Apart from the drawing of
// the letters, so that a view can paint them before it loads that.
import { clampUnitInterval } from '../color/color-primitives';
import { EMU_PER_PIXEL } from '../units/constants';
import { WORD_ART_SHADOW, wordArtRgb, type WordArtStyle } from './word-art';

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

const alphaHex = (opacity: number) =>
	Math.round(opacity * 255)
		.toString(16)
		.padStart(2, '0');

/** The glow and outer shadow as CSS shadow values, the glow first. */
export function wordArtShadowValues(style: WordArtStyle, scale?: number): string[] {
	const glow = wordArtGlowGeometry(style, scale);
	const shadow = wordArtShadowGeometry(style, scale);
	return [glow && { dx: 0, dy: 0, blur: glow.radius, ...glow }, shadow].flatMap((item) =>
		item
			? [`${item.dx}px ${item.dy}px ${item.blur}px #${item.color}${alphaHex(item.opacity)}`]
			: [],
	);
}

/** The same outer shadow (and glow, if any) in the style picker, worksheet drawing and document. */
export const wordArtCssShadow = (style: WordArtStyle, scale = 1): string | undefined =>
	wordArtShadowValues(style, scale).join(', ') || undefined;
