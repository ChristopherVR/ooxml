// The table's own shading (`w:tblPr/w:shd`), which only shows between cells that are apart.
import { isPercentageShading, percentageShadingColor } from './percentage-shading';
import type { Table } from './model';
import { parseRgbColor, parseTintShade } from './simple-types';
import { isThemeColorToken, resolveThemeColorReference } from './theme-color';
import type { ThemeCatalog } from './theme-model';

/** The RGB colour of a table's own shading, or undefined when it has none. */
export function tableShadingFill(
	table: Pick<Table, 'writtenProperties'>,
	theme: ThemeCatalog | undefined,
): string | undefined {
	const written = table.writtenProperties?.shd;
	if (!written || written.val === 'nil') return undefined;
	const token = written.themeFill;
	const tint = parseTintShade(written.themeFillTint);
	const shade = parseTintShade(written.themeFillShade);
	const themed =
		theme && token && isThemeColorToken(token)
			? resolveThemeColorReference(
					{
						token,
						...(tint !== undefined ? { tint } : {}),
						...(shade !== undefined ? { shade } : {}),
					},
					theme,
				)
			: undefined;
	const color = parseRgbColor(written.color);
	const pattern = { pattern: written.val, ...(color ? { color } : {}) };
	return percentageShadingColor(
		themed ?? parseRgbColor(written.fill),
		isPercentageShading(pattern) ? pattern : undefined,
	);
}
