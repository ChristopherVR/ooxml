// WordArt gradients in the colours of a theme. Apart from reading and painting them, which need no
// theme, so the main DrawingML entry carries none of it.
import { hexToRgbChannels, toHex } from '../color/color-primitives';
import { applyDrawingColorTransformList } from './color-transforms';
import type { DrawingColorTheme } from './drawing-color';
import type { DrawingColor } from './types';
import {
	isPlainWordArtColor,
	normalizeWordArtColor,
	normalizeWordArtGradient,
	wordArtGradientFrom,
	wordArtSolidFill,
	wordArtSrgb,
	type GradientPaintSource,
	type WordArtColors,
} from './word-art-gradient';
import { officeThemeColor } from './word-art-office-color';

/** The colours of `theme` as `RRGGBB`, with the Office theme's for a name it lacks. */
export const wordArtColors =
	(theme?: DrawingColorTheme): WordArtColors =>
	({ kind, value, transforms }) => {
		const known = officeThemeColor(value);
		const base = kind === 'scheme' ? known && (theme?.scheme(value) ?? known) : value;
		const channels = hexToRgbChannels(base ?? '');
		if (!channels) return '000000';
		const { r, g, b } = applyDrawingColorTransformList(channels, transforms);
		return [r, g, b].map(toHex).join('').toUpperCase();
	};

/** A colour as sRGB with its opacity, which is all a painter needs. */
const resolved = (color: DrawingColor, rgb: WordArtColors): DrawingColor => ({
	...wordArtSrgb(rgb(color)),
	transforms: color.transforms.filter(({ name }) => name === 'alpha'),
});

/**
 * The style with the theme colours of its fill or gradient replaced by what they are in `theme`, for painters
 * that know no theme; the Office theme's for a colour it lacks. Never saved: the document keeps the theme references.
 */
export function resolveWordArtTheme<T extends GradientPaintSource>(
	style: T,
	theme: DrawingColorTheme | undefined,
): T {
	const gradient = normalizeWordArtGradient(style.gradient);
	const solid = !gradient && normalizeWordArtColor(style.fillColor);
	if (solid) {
		const { fillColor: _reference, ...rest } = style;
		const paint = wordArtSolidFill(resolved(solid, wordArtColors(theme)));
		return { ...rest, ...paint } as T;
	}
	if (!gradient?.stops || gradient.stops.every(({ color }) => isPlainWordArtColor(color)))
		return style;
	const rgb = wordArtColors(theme);
	const stops = gradient.stops.map(({ position, color }) => ({
		position,
		color: resolved(color, rgb),
	}));
	return { ...style, ...wordArtGradientFrom(stops, gradient.angle, undefined, gradient) };
}
