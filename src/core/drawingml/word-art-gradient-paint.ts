// A WordArt gradient as a painter needs it: every stop, its colour plain.
import {
	normalizeWordArtGradient,
	plainWordArtColor,
	wordArtRgb,
	wordArtSrgb,
	type WordArtGradient,
	type WordArtGradientStop,
} from './word-art-gradient';

/** A gradient ready to paint: sRGB `RRGGBB` colours at offsets from 0 to 1. */
export interface WordArtGradientPaint {
	angle: number;
	stops: { offset: number; color: string }[];
}

export interface GradientPaintSource {
	fill: string;
	gradient?: WordArtGradient;
}

/** The style's stops, including those of the two-colour form; one stop and no angle when solid. */
export function wordArtGradientStops(style: GradientPaintSource): {
	angle?: number;
	stops: WordArtGradientStop[];
} {
	const gradient = normalizeWordArtGradient(style.gradient);
	const stop = (position: number, rgb: string) => ({ position, color: wordArtSrgb(rgb) });
	const from = stop(0, wordArtRgb(style.fill) ?? '26374A');
	return gradient
		? { angle: gradient.angle, stops: gradient.stops ?? [from, stop(100000, gradient.end)] }
		: { stops: [from] };
}

/** The gradient's colours and offsets; resolve theme colours before (`resolveWordArtTheme`). */
export function wordArtGradientPaint(style: GradientPaintSource): WordArtGradientPaint | undefined {
	const { angle, stops } = wordArtGradientStops(style);
	if (angle === undefined) return undefined;
	return {
		angle,
		stops: stops.map(({ position, color }) => ({
			offset: position / 100000,
			color: plainWordArtColor(color),
		})),
	};
}
