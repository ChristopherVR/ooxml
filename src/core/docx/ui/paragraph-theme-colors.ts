import type { ParagraphFormatting } from '../model';
import type { ThemeCatalog } from '../theme-model';
import { resolveThemeColorReference } from '../theme-color';
import type { TableBorderSide } from '../table-model';

/** A border side with its theme colour, if any, resolved into `color` against `theme`. */
export function themedBorderSide<T extends TableBorderSide>(side: T, theme: ThemeCatalog): T {
	if (!side.themeColor) return side;
	const color = resolveThemeColorReference(
		{
			token: side.themeColor,
			...(side.themeTint !== undefined ? { tint: side.themeTint } : {}),
			...(side.themeShade !== undefined ? { shade: side.themeShade } : {}),
		},
		theme,
	);
	return color ? { ...side, color } : side;
}

/**
 * Paragraph formatting with its theme-coloured shading and borders resolved into the cached
 * `shadingFill` and side colours, so a theme change repaints them as Word does. Without a theme,
 * or without theme references, the formatting is returned unchanged.
 */
export function withParagraphThemeColors(
	formatting: ParagraphFormatting,
	theme: ThemeCatalog | undefined,
): ParagraphFormatting {
	if (!theme) return formatting;
	let result = formatting;
	const fill =
		formatting.shadingThemeFill && resolveThemeColorReference(formatting.shadingThemeFill, theme);
	if (fill) result = { ...result, shadingFill: fill };
	const borders = formatting.borders;
	if (borders && Object.values(borders).some((side) => side?.themeColor)) {
		const themed: typeof borders = {};
		for (const [key, side] of Object.entries(borders) as [keyof typeof borders, TableBorderSide][])
			if (side) themed[key] = themedBorderSide(side, theme);
		result = { ...result, borders: themed };
	}
	return result;
}
