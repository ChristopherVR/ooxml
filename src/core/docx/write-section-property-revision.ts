// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
/** Writes a section's tracked property change (`w:sectPrChange`) where it differs from the source. */
import type { SectionProperties } from './model';
import { writeSectionProperties } from './write-section-properties';
import { orderSectionProperties } from './element-order';
import { recorded, syncChange } from './write-property-revisions';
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
		const temp = (source?.cloneNode(true) as XmlElement | undefined) ?? makeW(doc, 'sectPr');
		const fields = { ...(base ?? section), ...prior } as Record<string, unknown>;
		for (const key of Object.keys(section.formatRevision?.previousProperties ?? {}))
			if (!(key in prior)) delete fields[key];
		writeSectionProperties(doc, temp, fields as unknown as SectionProperties, base);
		// Word writes only the properties it changed, an unset one with its default value.
		const named = sectionElementsOf(Object.keys(section.formatRevision?.previousProperties ?? {}));
		const keep = new Set(named);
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

const SECTION_ELEMENTS: Record<string, string> = {
	type: 'type',
	pageWidthTwips: 'pgSz',
	pageHeightTwips: 'pgSz',
	orientation: 'pgSz',
	marginTopTwips: 'pgMar',
	marginRightTwips: 'pgMar',
	marginBottomTwips: 'pgMar',
	marginLeftTwips: 'pgMar',
	headerDistanceTwips: 'pgMar',
	footerDistanceTwips: 'pgMar',
	gutterTwips: 'pgMar',
	paperSource: 'paperSrc',
	pageBorders: 'pgBorders',
	lineNumbering: 'lnNumType',
	lineNumberSettings: 'lnNumType',
	pageNumbering: 'pgNumType',
	columns: 'cols',
	formProtection: 'formProt',
	verticalAlign: 'vAlign',
	titlePage: 'titlePg',
	rtlGutter: 'rtlGutter',
	documentLineGrid: 'docGrid',
	documentGrid: 'docGrid',
};
/** The value Word writes for a property a section did not set before the change. */
const SECTION_DEFAULTS: Record<string, Record<string, string>> = {
	vAlign: { val: 'top' },
	lnNumType: { countBy: '0' },
	titlePg: { val: '0' },
	rtlGutter: { val: '0' },
	formProt: { val: '1' },
	pgNumType: {},
	pgBorders: {},
	paperSrc: {},
};
const sectionElementsOf = (keys: string[]) =>
	keys.flatMap((key) => (Object.hasOwn(SECTION_ELEMENTS, key) ? [SECTION_ELEMENTS[key]!] : []));
