/** Shapes the designs in `deck-designs.ts` are composed of. */
import type { PptxThemeColorRef, PptxThemeColorSchemeName } from '../types/color-ref';
import type { DecorShape } from './deck-design-types';

export const SLIDE = { width: 1280, height: 720 } as const;

/** A theme colour, optionally adjusted (`{ lumMod: 0.85 }`). */
export const ink = (
	scheme: PptxThemeColorSchemeName,
	adjust: Omit<PptxThemeColorRef, 'scheme'> = {},
): PptxThemeColorRef => ({ scheme, ...adjust });

export const block = (
	x: number,
	y: number,
	width: number,
	height: number,
	fill: DecorShape['fill'] & {},
): DecorShape => ({ preset: 'rect', x, y, width, height, fill });

export const ring = (
	cx: number,
	cy: number,
	radius: number,
	color: PptxThemeColorRef,
	width: number,
): DecorShape => ({
	preset: 'ellipse',
	x: cx - radius,
	y: cy - radius,
	width: radius * 2,
	height: radius * 2,
	line: { color, width },
});

export const dot = (
	cx: number,
	cy: number,
	radius: number,
	fill: PptxThemeColorRef,
): DecorShape => ({
	preset: 'ellipse',
	x: cx - radius,
	y: cy - radius,
	width: radius * 2,
	height: radius * 2,
	fill,
});

/** A quarter of a disc filling a square; `corner` is where its centre sits. */
export function quarter(
	x: number,
	y: number,
	size: number,
	corner: 'tl' | 'tr' | 'bl' | 'br',
	fill: PptxThemeColorRef,
): DecorShape {
	const s = size;
	// The distance of a cubic Bezier's handles that draws a quarter circle.
	const near = Math.round(s * (1 - 0.5523) * 100) / 100;
	const far = Math.round(s * 0.5523 * 100) / 100;
	const path = {
		br: `M ${s} 0 L ${s} ${s} L 0 ${s} C 0 ${near} ${near} 0 ${s} 0 Z`,
		bl: `M 0 0 C ${far} 0 ${s} ${near} ${s} ${s} L 0 ${s} Z`,
		tl: `M 0 0 L ${s} 0 C ${s} ${far} ${far} ${s} 0 ${s} Z`,
		tr: `M 0 0 L ${s} 0 L ${s} ${s} C ${near} ${s} 0 ${far} 0 0 Z`,
	}[corner];
	return { path, x, y, width: s, height: s, fill };
}

/** A long low rise along the bottom edge, `lean` (0 to 1) saying where its top is. */
export function hill(height: number, lean: number, fill: PptxThemeColorRef): DecorShape {
	const { width } = SLIDE;
	const top = Math.round(width * lean);
	const left = Math.round(height * (lean < 0.5 ? 0.45 : 0.95));
	const right = Math.round(height * (lean < 0.5 ? 0.95 : 0.45));
	return {
		path: `M 0 ${left} C ${Math.round(top * 0.45)} ${Math.round(left * 0.4)} ${Math.round(top * 0.7)} 0 ${top} 0 C ${Math.round(top + (width - top) * 0.35)} 0 ${Math.round(top + (width - top) * 0.6)} ${Math.round(right * 0.5)} ${width} ${right} L ${width} ${height} L 0 ${height} Z`,
		x: 0,
		y: SLIDE.height - height,
		width,
		height,
		fill,
	};
}
