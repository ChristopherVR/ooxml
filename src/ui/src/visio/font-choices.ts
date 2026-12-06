import type { VisioDocument } from 'ooxml-core/visio';
import { visioFontFamilies } from 'ooxml-core/visio/ui';
import { buildFontCatalog } from '../fonts/catalog';
import { OFFICE_FONT_FAMILIES } from '../fonts/office-families';

/**
 * The families the Font box and Font dialog offer: the fonts the drawing already uses first, then
 * the shared catalogue every Office product lists, so a new drawing still has fonts to pick. A
 * family the drawing does not list yet is added to its font table when it is applied.
 */
export function visioFontChoices(document: VisioDocument | null | undefined): string[] {
	return buildFontCatalog({
		embeddedFonts: document ? visioFontFamilies(document) : [],
		allFonts: OFFICE_FONT_FAMILIES,
	}).flatMap((group) => group.entries.map((entry) => entry.family));
}
