/**
 * A colour as CSS paints it at an opacity. It has a module of its own because it checks the colour
 * it is given (`css-paint`), which a page that only converts colours does not download.
 */
import { clampUnitInterval, hexToRgbChannels } from './color-primitives';
import { cssPaint } from './css-paint';

/**
 * Convert a hex colour to an `rgba()` CSS colour string with the
 * given opacity. If `opacity` is `undefined`, the original hex
 * string is returned unchanged.
 *
 * @param color - A `#RRGGBB` hex colour string.
 * @param opacity - Opacity value in [0, 1], or `undefined` for full opacity.
 * @returns A CSS colour string (either the original colour or an `rgba(...)` string); text that is
 * no colour is `transparent`, since callers place the result inside a gradient or a filter.
 */
export function colorWithOpacity(color: string, opacity: number | undefined): string {
	const rgb = opacity === undefined ? null : hexToRgbChannels(color);
	if (!rgb || opacity === undefined) {
		return color ? (cssPaint(color) ?? 'transparent') : color;
	}
	return `rgba(${rgb.r}, ${rgb.g}, ${rgb.b}, ${clampUnitInterval(opacity)})`;
}
