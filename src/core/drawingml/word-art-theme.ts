// WordArt gradients in the colours of a theme. Apart from reading and painting them, which need no
// theme, so the main DrawingML entry carries none of it.
import { hexToRgbChannels, toHex } from '../color/color-primitives';
import { applyDrawingColorTransformList } from './color-transforms';
import type { DrawingColorTheme } from './drawing-color';
import { OFFICE_COLORS } from './office-theme-colors';
import {
	isPlainWordArtColor,
	normalizeWordArtGradient,
	wordArtGradientFrom,
	wordArtSrgb,
	type WordArtColors,
} from './word-art-gradient';
import type { GradientPaintSource } from './word-art-gradient-paint';

/** Every theme colour name with its place among the Office theme's colours. */
const PLACES: Readonly<Record<string, number>> = {
	...{ bg1: 0, lt1: 0, tx1: 1, dk1: 1, bg2: 2, lt2: 2, tx2: 3, dk2: 3, hlink: 10, folHlink: 11 },
	...Object.fromEntries([1, 2, 3, 4, 5, 6].map((n) => [`accent${n}`, n + 3])),
};

/** The colours of `theme` as `RRGGBB`, with the Office theme's for a name it lacks. */
export const wordArtColors =
	(theme?: DrawingColorTheme): WordArtColors =>
	({ kind, value, transforms }) => {
		const known = Object.hasOwn(PLACES, value) ? OFFICE_COLORS[PLACES[value]!] : undefined;
		const base = kind === 'scheme' ? known && (theme?.scheme(value) ?? known) : value;
		const channels = hexToRgbChannels(base ?? '');
		if (!channels) return '000000';
		const { r, g, b } = applyDrawingColorTransformList(channels, transforms);
		return [r, g, b].map(toHex).join('').toUpperCase();
	};

/**
 * The style with its gradient's theme colours replaced by what they are in `theme`, for painters
 * that know no theme; the Office theme's for a colour it lacks. Never saved: the document keeps the theme references.
 */
export function resolveWordArtTheme<T extends GradientPaintSource>(
	style: T,
	theme: DrawingColorTheme | undefined,
): T {
	const gradient = normalizeWordArtGradient(style.gradient);
	if (!gradient?.stops || gradient.stops.every(({ color }) => isPlainWordArtColor(color)))
		return style;
	const rgb = wordArtColors(theme);
	const stops = gradient.stops.map(({ position, color }) => ({
		position,
		color: wordArtSrgb(rgb(color)),
	}));
	return { ...style, ...wordArtGradientFrom(stops, gradient.angle) };
}
