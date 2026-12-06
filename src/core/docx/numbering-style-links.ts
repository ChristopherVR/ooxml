// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Style-linked numbering (ECMA-376 17.9.21 numStyleLink, 17.9.27 styleLink): a numbering style
// in styles.xml names a list with `w:pPr/w:numPr/w:numId`; an abstract definition with
// `w:numStyleLink` takes its levels from that list, as Word draws it.
import type { NumberingCatalog } from './numbering-model';
import { children, first, getW, type XmlElement } from './xml';

/** The `numId` each numbering style (`w:type="numbering"`) names, by style id. */
export function numberingStyleLists(stylesRoot: XmlElement): Map<string, string> {
	const lists = new Map<string, string>();
	for (const style of children(stylesRoot, 'style')) {
		if (getW(style, 'type') !== 'numbering') continue;
		const id = getW(style, 'styleId');
		const numId = getW(first(first(first(style, 'pPr'), 'numPr'), 'numId'), 'val');
		if (id && numId) lists.set(id, numId);
	}
	return lists;
}

/**
 * Resolves each `w:numStyleLink` of `catalog` to the list its numbering style names
 * (`linkedNumId`), in place while the catalog is being loaded. Returns a warning for each link
 * that names no numbering style with a list; such a definition keeps its own levels.
 */
export function linkNumberingStyles(
	catalog: NumberingCatalog,
	lists: ReadonlyMap<string, string>,
): string[] {
	const warnings: string[] = [];
	for (const abstract of Object.values(catalog.abstractNums)) {
		const style = abstract.numStyleLink;
		if (style === undefined) continue;
		const numId = lists.get(style);
		if (numId !== undefined && Object.hasOwn(catalog.nums, numId)) abstract.linkedNumId = numId;
		else warnings.push(`Numbering style "${style}" of abstractNum ${abstract.id} names no list.`);
	}
	return warnings;
}
