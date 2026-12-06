import { isLigatures, type Ligatures, WORD_2010_NS, writeWord2010RunProperty } from './ligatures';
import { elements, type XmlDocument, type XmlElement } from './xml';

const NUMBER_SPACING = ['default', 'proportional', 'tabular'] as const;
const NUMBER_FORM = ['default', 'lining', 'oldStyle'] as const;

export interface NumberTypography {
	/** `w14:numSpacing`; omission inherits, while `default` uses the font's default. */
	numSpacing?: (typeof NUMBER_SPACING)[number];
	/** `w14:numForm`; omission inherits, while `default` uses the font's default. */
	numForm?: (typeof NUMBER_FORM)[number];
}

export const isNumberSpacing = (
	value: unknown,
): value is NonNullable<NumberTypography['numSpacing']> =>
	NUMBER_SPACING.some((option) => option === value);
export const isNumberForm = (value: unknown): value is NonNullable<NumberTypography['numForm']> =>
	NUMBER_FORM.some((option) => option === value);

export function parseOpenTypeRunProperties(
	props: XmlElement,
	formatting: NumberTypography & { ligatures?: Ligatures },
): void {
	let seenLigatures = false;
	for (const child of elements(props)) {
		if (child.namespaceURI !== WORD_2010_NS) continue;
		const value = child.getAttributeNS(WORD_2010_NS, 'val');
		if (child.localName === 'ligatures' && !seenLigatures) {
			if (isLigatures(value)) formatting.ligatures = value;
			seenLigatures = true;
		}
		if (child.localName === 'numSpacing' && isNumberSpacing(value)) formatting.numSpacing = value;
		if (child.localName === 'numForm' && isNumberForm(value)) formatting.numForm = value;
	}
}

export function writeNumberTypography(
	doc: XmlDocument,
	props: XmlElement,
	formatting: NumberTypography,
	changed: (key: keyof NumberTypography) => boolean,
): void {
	if (changed('numSpacing'))
		writeWord2010RunProperty(doc, props, 'numSpacing', formatting.numSpacing);
	if (changed('numForm')) writeWord2010RunProperty(doc, props, 'numForm', formatting.numForm);
}
