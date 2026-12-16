/**
 * color-swatches.ts: the "Standard Colors" row of PowerPoint's colour pickers (font colour,
 * highlight, the Draw pens, the Inspector swatches and Table Design > Shading), shared by every
 * binding.
 *
 * It is Office's own row, Dark Red to Purple, taken from `OFFICE_STANDARD_COLORS` in
 * `ooxml-core/color`: the one list Word, Excel and Visio show through `office-ui-color-grid`, so
 * no product or binding keeps a second copy.
 *
 * Each swatch carries the dictionary key of its name (`labelKey`) beside the English `label`;
 * {@link officeColorSwatchLabel} resolves it through the binding's translator so a tooltip
 * follows the viewer's locale.
 *
 * @module render/color-swatches
 */
import { OFFICE_STANDARD_COLORS } from 'ooxml-core/color';
import { translateOr, type Translate } from 'ooxml-core/i18n';

/** One entry in the Office standard colour swatch grid. */
export interface OfficeColorSwatch {
	/** Swatch colour as a lower-case `#rrggbb` hex string. */
	hex: string;
	/** English fallback name for the swatch (used for tooltips/aria-labels). */
	label: string;
	/** Dictionary key of the name (`pptx.colorPicker.officeStandard.*`). */
	labelKey: string;
	/** Stable id from the name: `darkRed`, `lightGreen`. */
	id: string;
}

/** "Light Green" to `lightGreen`. */
function swatchId(label: string): string {
	const words = label.split(/\s+/u);
	return words
		.map((word, index) =>
			index === 0 ? word.toLowerCase() : word.charAt(0).toUpperCase() + word.slice(1).toLowerCase(),
		)
		.join('');
}

/** Office's ten Standard Colors, Dark Red to Purple, in their on-screen order. */
export const OFFICE_COLOR_SWATCHES: readonly OfficeColorSwatch[] = OFFICE_STANDARD_COLORS.map(
	(swatch) => {
		const id = swatchId(swatch.label);
		return {
			hex: swatch.hex,
			label: swatch.label,
			labelKey: `pptx.colorPicker.officeStandard.${id}`,
			id,
		};
	},
);

/**
 * The same catalogue flattened to bare `#rrggbb` hex strings, in the same
 * order as {@link OFFICE_COLOR_SWATCHES}. A drop-in replacement for the
 * `readonly string[]` swatch lists the vanilla and Svelte bindings each
 * hardcoded locally before this module existed.
 */
export const OFFICE_COLOR_SWATCH_HEXES: readonly string[] = OFFICE_COLOR_SWATCHES.map(
	(swatch) => swatch.hex,
);

/** A standard swatch's name in the viewer's locale (English without a translator or a key). */
export function officeColorSwatchLabel(swatch: OfficeColorSwatch, translate?: Translate): string {
	return translateOr(translate, swatch.labelKey, swatch.label);
}
