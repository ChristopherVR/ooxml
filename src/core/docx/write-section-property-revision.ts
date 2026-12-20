// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
/** Writes a section's tracked property change (`w:sectPrChange`) where it differs from the source. */
import type { SectionProperties } from './model';
import { writeSectionProperties } from './write-section-properties';
import { orderSectionProperties } from './element-order';
import { recorded, syncChange } from './write-property-revisions';
import { SECTION_ELEMENT_KEYS } from './property-revisions';
import { first, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** Brings a section's `w:sectPrChange` in line with the model (`source` is the original sectPr). */
export function writeSectionPropertyRevision(
	doc: XmlDocument,
	sectPr: XmlElement,
	section: SectionProperties,
	base: SectionProperties | undefined,
	source: XmlElement | undefined,
): void {
	syncChange(doc, sectPr, 'sectPr', section.formatRevision, base?.formatRevision, () => {
		const prior = recorded<SectionProperties>(section.formatRevision);
		const keys = Object.keys(section.formatRevision?.previousProperties ?? {});
		const temp = (source?.cloneNode(true) as XmlElement | undefined) ?? makeW(doc, 'sectPr');
		const fields = { ...(base ?? section), ...prior } as Record<string, unknown>;
		for (const key of keys) if (!(key in prior)) delete fields[key];
		writeSectionProperties(doc, temp, fields as unknown as SectionProperties, unwritten(base));
		// Word writes only the properties it changed, an unset one with its default value.
		const keep = new Set(sectionElementsOf(keys));
		for (const child of Array.from(temp.childNodes))
			if (child.nodeType !== 1 || !keep.has((child as XmlElement).localName))
				temp.removeChild(child);
		for (const name of keep)
			if (!first(temp, name) && Object.hasOwn(SECTION_DEFAULTS, name)) {
				const element = makeW(doc, name);
				for (const [attribute, value] of Object.entries(SECTION_DEFAULTS[name]!))
					element.setAttributeNS(WORD_NS, `w:${attribute}`, value);
				temp.appendChild(element);
			}
		orderSectionProperties(temp);
		return temp;
	});
}

/**
 * The section as its clone of the source XML holds it, for the writer's "only what changed" test. The page size and
 * margins are not the source's: the document writer sets them on the final section from the model's page before
 * sections are written, so a clone of it already holds the new geometry. Naming them unwritten makes the snapshot
 * write its own, whole `w:pgSz` and `w:pgMar`, instead of the new width and height under the old orientation.
 */
function unwritten(base: SectionProperties | undefined): SectionProperties | undefined {
	if (!base) return base;
	const held: Record<string, unknown> = { ...base };
	for (const element of ['pgSz', 'pgMar'])
		for (const key of SECTION_ELEMENT_KEYS[element] ?? []) delete held[key];
	return held as unknown as SectionProperties;
}

/** The value Word writes for a property a section did not set before the change. */
const SECTION_DEFAULTS: Record<string, Record<string, string>> = {
	// The active section omits the default break, but the relative snapshot must name it.
	type: { val: 'nextPage' },
	vAlign: { val: 'top' },
	lnNumType: { countBy: '0' },
	titlePg: { val: '0' },
	rtlGutter: { val: '0' },
	formProt: { val: '1' },
	pgNumType: {},
	pgBorders: {},
	paperSrc: {},
	docGrid: { type: 'default' },
};
/** The `w:sectPr` children that hold `keys`. */
const sectionElementsOf = (keys: string[]) =>
	Object.entries(SECTION_ELEMENT_KEYS).flatMap(([element, held]) =>
		held.some((key) => keys.includes(key)) ? [element] : [],
	);
