/**
 * Where WordArt's lines go and how they are painted, as `renderWordArtSvg` draws them: one font
 * size fitted to the box, each line centred on its warp path (or on a straight baseline), the
 * fill or gradient, the outline and the outer shadow. Shared by the SVG preview and
 * the PDF export, so both place the text the same way. DOM-free.
 */
import { EMU_PER_PIXEL } from '../units/constants';
import { buildWarpPath, WARP_PATH_GENERATORS } from './text-warp-path';
import { WORD_ART_OUTLINE_EMU, wordArtRgb, type WordArtStyle } from './word-art';
import {
	wordArtGlowGeometry,
	wordArtReflectionGeometry,
	wordArtShadowGeometry,
	type WordArtGlowGeometry,
	type WordArtReflectionGeometry,
	type WordArtShadowGeometry,
} from './word-art-effects';
import {
	wordArtGradientPaint,
	wordArtOpacity,
	type WordArtGradientPaint,
} from './word-art-gradient';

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
		outline: outline
			? { color: outline, width: (WORD_ART_OUTLINE_EMU / EMU_PER_PIXEL) * scale }
			: undefined,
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
