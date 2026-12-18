import { isLigatures, type Ligatures, WORD_2010_NS } from './ligatures';
import { first } from '../xml/index';
import type { XmlElement } from './xml';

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
	for (const [name, valid] of [
		['ligatures', isLigatures],
		['numSpacing', isNumberSpacing],
		['numForm', isNumberForm],
	] as const) {
		const value = first(props, name, WORD_2010_NS)?.getAttributeNS(WORD_2010_NS, 'val');
		if (valid(value)) Object.assign(formatting, { [name]: value });
	}
}
