// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { applyThemeLuminance, hexToRgbChannels, hslToRgb, rgbToHsl, toHex } from '../color/index';
import { DEFAULT_THEME_COLOR_MAP } from '../drawingml/theme-model';
import type {
	ThemeCatalog,
	ThemeColorReference,
	ThemeColorSlot,
	ThemeColorToken,
} from './theme-model';
import { isStThemeColor, ST_ThemeColor } from './generated/wml-simple-types';

export const THEME_COLOR_TOKENS = ST_ThemeColor;
export function isThemeColorToken(value: string): value is ThemeColorToken {
	return isStThemeColor(value);
}

const TOKEN_TO_SLOT: Partial<Record<ThemeColorToken, ThemeColorSlot>> = {
	dark1: 'dk1',
	light1: 'lt1',
	dark2: 'dk2',
	light2: 'lt2',
	accent1: 'accent1',
	accent2: 'accent2',
	accent3: 'accent3',
	accent4: 'accent4',
	accent5: 'accent5',
	accent6: 'accent6',
	hyperlink: 'hlink',
	followedHyperlink: 'folHlink',
};

/** Resolves a `w:themeColor` token to the theme's `#RRGGBB` scheme color, before tint/shade. */
export function resolveThemeColorToken(
	token: ThemeColorToken,
	theme: ThemeCatalog,
): string | undefined {
	const logical: Partial<Record<ThemeColorToken, 'bg1' | 'tx1' | 'bg2' | 'tx2'>> = {
		background1: 'bg1',
		text1: 'tx1',
		background2: 'bg2',
		text2: 'tx2',
	};
	const logicalKey = logical[token];
	if (logicalKey) {
		// Word's conventional bg/tx defaults apply when settings.xml has no clrSchemeMapping.
		const slot = theme.colorMapping[logicalKey] ?? DEFAULT_THEME_COLOR_MAP[logicalKey];
		return theme.colors[slot];
	}
	const slot = TOKEN_TO_SLOT[token];
	return slot ? theme.colors[slot] : undefined;
}

/*
 * WordprocessingML transforms HSL luminance, as the shared Office theme palette does.
 * Keep the authored byte fraction instead of rounding it to a DrawingML palette percentage.
 * This differs from DrawingML's linear-light tint/shade transforms (MS-OI29500 17.3.2.6).
 */

/** Mixes toward black; `fraction` 0 = black, 1 = unchanged, per Word's `themeShade`. */
export function applyThemeShade(hex: string, fraction: number): string {
	if (!/^#?[0-9a-fA-F]{6}$/.test(hex)) return hex;
	return applyThemeLuminance(hex, fraction).toUpperCase();
}
/** Mixes toward white; `fraction` 0 = white, 1 = unchanged, per Word's `themeTint`. */
export function applyThemeTint(hex: string, fraction: number): string {
	const rgb = /^#?[0-9a-fA-F]{6}$/.test(hex) && hexToRgbChannels(hex);
	if (!rgb) return hex;
	const { h, s, l } = rgbToHsl(rgb.r, rgb.g, rgb.b);
	// Native Word tint swatches follow a byte-scale hue interpolation between
	// the lowest and highest RGB channels. Keep the original hue when the tint is an identity.
	const sector = Math.floor(h / 60);
	const hueFraction = h / 60 - sector;
	const descending = sector % 2 !== 0;
	const mix = descending ? 1 - hueFraction : hueFraction;
	const step = Math.floor(mix * 255 + 1e-8) / 255;
	const hue = fraction === 1 ? h : (sector + (descending ? 1 - step : step)) * 60;
	const color = hslToRgb(hue, s, l * fraction + (1 - fraction), (value) =>
		Math.floor(value + 1e-6),
	);
	return `#${toHex(color.r)}${toHex(color.g)}${toHex(color.b)}`;
}

/** Parses Word's two-hex-digit `themeTint`/`themeShade` byte into a [0,1] fraction. */
export function themeByteToFraction(value: string | undefined): number | undefined {
	if (value === undefined || !/^[0-9a-fA-F]{2}$/.test(value)) return undefined;
	return Number.parseInt(value, 16) / 255;
}
/** Serializes a [0,1] fraction back into Word's two-hex-digit byte form. */
export function fractionToThemeByte(fraction: number): string {
	return toHex(Math.round(Math.min(1, Math.max(0, fraction)) * 255));
}

/** Resolves a theme color reference (token + optional tint/shade) to a `#RRGGBB` hex string. */
export function resolveThemeColorReference(
	ref: ThemeColorReference,
	theme: ThemeCatalog,
): string | undefined {
	const base = resolveThemeColorToken(ref.token, theme);
	if (!base) return undefined;
	let hex = `#${base.replace(/^#/, '')}`;
	if (ref.tint !== undefined) hex = applyThemeTint(hex, ref.tint);
	else if (ref.shade !== undefined) hex = applyThemeShade(hex, ref.shade);
	return hex;
}
