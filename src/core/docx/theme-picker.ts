import {
	describeThemePaletteSwatch,
	hexToRgbChannels,
	rgbToHsl,
	THEME_PALETTE_COLUMN_NAMES,
	themePaletteVariantsForLuminance,
	type ThemePaletteColumn,
	type ThemePaletteVariant,
} from '../color/index';
import { defaultWordTheme } from './default-theme';
import { resolveThemeColorReference } from './theme-color';
import type { ThemeCatalog, ThemeColorReference } from './theme-model';

/** The theme colour each column of Word's Theme Colors grid stores, left to right. */
export const WORD_THEME_PICKER_TOKENS = [
	'background1',
	'text1',
	'background2',
	'text2',
	'accent1',
	'accent2',
	'accent3',
	'accent4',
	'accent5',
	'accent6',
] as const;

/**
 * The theme reference Word stores for a swatch of its Theme Colors grid: the column's theme
 * colour, and for "Lighter N%" a `w:themeTint` (or for "Darker N%" a `w:themeShade`) byte of
 * 255 x (100 - N) / 100 rounded half up: Lighter 50% of Text 1 is `80` (7F7F7F), Lighter 35% `A6`
 * (595959), Darker 15% of Background 1 `D9`, as 2,744 Word-saved documents carry them. (The
 * object model's `TintAndShade` truncates instead, giving `7F`, `A5` and `D8`.)
 */
export function wordThemePickerReference(
	column: number,
	variant?: ThemePaletteVariant,
): ThemeColorReference | undefined {
	const token = WORD_THEME_PICKER_TOKENS[column];
	if (!token) return undefined;
	if (!variant) return { token };
	const byte = Math.round((255 * (100 - variant.percent)) / 100);
	return variant.kind === 'lighter' ? { token, tint: byte / 255 } : { token, shade: byte / 255 };
}

/**
 * Word's Theme Colors grid for a document theme: each column's base colour (Background 1 and
 * Text 1 through the document's colour mapping) over its five variants, each swatch the colour
 * Word caches for that reference, so the grid shows exactly what the pick will paint. Without a
 * document theme, the Office theme's.
 */
export function wordThemePickerPalette(
	theme: ThemeCatalog = defaultWordTheme(),
	names: readonly string[] = THEME_PALETTE_COLUMN_NAMES,
): ThemePaletteColumn[] {
	return WORD_THEME_PICKER_TOKENS.map((token, column) => {
		const name = names[column] ?? THEME_PALETTE_COLUMN_NAMES[column]!;
		const hex = (reference: ThemeColorReference) =>
			(resolveThemeColorReference(reference, theme) ?? '#000000').toLowerCase();
		const base = hex({ token });
		const rgb = hexToRgbChannels(base)!;
		return {
			name,
			base: { hex: base, label: name },
			variants: themePaletteVariantsForLuminance(rgbToHsl(rgb.r, rgb.g, rgb.b).l).map(
				(variant) => ({
					hex: hex(wordThemePickerReference(column, variant)!),
					label: describeThemePaletteSwatch(name, variant),
					variant,
				}),
			),
		};
	});
}
