import { resolveThemeColorReference } from './theme-color';
import type { ThemeCatalog, ThemeColorReference } from './theme-model';
import type { TableBorderSide } from './table-model';
import type { PageBorders } from './section-model';

type ThemedSide = Pick<TableBorderSide, 'color' | 'themeColor' | 'themeTint' | 'themeShade'>;

/** A border side's theme colour (`w:themeColor`, `w:themeTint`, `w:themeShade`) as a reference. */
export function borderThemeReference(
	side: ThemedSide | null | undefined,
): ThemeColorReference | undefined {
	if (!side?.themeColor) return undefined;
	return {
		token: side.themeColor,
		...(side.themeTint !== undefined ? { tint: side.themeTint } : {}),
		...(side.themeShade !== undefined ? { shade: side.themeShade } : {}),
	};
}

/** The border side fields that store `theme`, or none for a literal colour. */
export function borderThemeFields(
	theme: ThemeColorReference | undefined,
): Pick<TableBorderSide, 'themeColor' | 'themeTint' | 'themeShade'> {
	if (!theme) return {};
	return {
		themeColor: theme.token,
		...(theme.tint !== undefined ? { themeTint: theme.tint } : {}),
		...(theme.shade !== undefined ? { themeShade: theme.shade } : {}),
	};
}

/** `side` drawn in its theme colour under `theme`, so a theme change repaints it; else unchanged. */
export function themedBorderSide<T extends ThemedSide>(
	side: T,
	theme: ThemeCatalog | undefined,
): T {
	const reference = borderThemeReference(side);
	const color = theme && reference && resolveThemeColorReference(reference, theme);
	return color ? { ...side, color } : side;
}

/** Page borders with each side's theme colour resolved under `theme` (Print Layout draws these). */
export function themedPageBorders(
	borders: PageBorders | undefined,
	theme: ThemeCatalog | undefined,
): PageBorders | undefined {
	if (!borders || !theme) return borders;
	const result: PageBorders = { ...borders };
	for (const side of ['top', 'left', 'bottom', 'right'] as const) {
		const value = borders[side];
		if (value) result[side] = themedBorderSide(value, theme);
	}
	return result;
}
