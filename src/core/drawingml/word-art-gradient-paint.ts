// A WordArt gradient as a painter needs it: every stop, theme colours resolved.
import type { DrawingColorTheme } from './drawing-color';
import {
	normalizeWordArtGradient,
	wordArtColorRgb,
	wordArtGradientFrom,
	wordArtRgb,
	wordArtSrgb,
	type WordArtGradient,
	type WordArtGradientStop,
} from './word-art-gradient';
import { wordArtTheme } from './word-art-theme';

/** A gradient ready to paint: sRGB `RRGGBB` colours at offsets from 0 to 1. */
export interface WordArtGradientPaint {
	angle: number;
	stops: { offset: number; color: string }[];
}

export interface GradientPaintSource {
	fill: string;
	gradient?: WordArtGradient;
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

/**
 * The style with its gradient's theme colours replaced by what they are in `theme`, for painters
 * that know no theme; the Office theme's for a colour it lacks. Never saved: the document keeps the theme references.
 */
export function resolveWordArtTheme<T extends GradientPaintSource>(
	style: T,
	theme: DrawingColorTheme | undefined,
): T {
	const gradient = normalizeWordArtGradient(style.gradient);
	if (!gradient?.stops?.some((stop) => stop.color.kind !== 'srgb')) return style;
	const colors = wordArtTheme(theme);
	const stops = gradient.stops.map(({ position, color }) => ({
		position,
		color: wordArtSrgb(wordArtColorRgb(color, colors)),
	}));
	return { ...style, ...wordArtGradientFrom(stops, gradient.angle) };
}

/** The gradient's colours and offsets; resolve theme colours before (`resolveWordArtTheme`). */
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
