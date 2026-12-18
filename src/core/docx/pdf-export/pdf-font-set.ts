import { RankedPdfFontSet } from '../../pdf/write/pdf-ranked-font-set';

/** Word keeps the supplied fonts and substitutions fixed for one export. */
export class DocxPdfFontSet extends RankedPdfFontSet {
	readonly #families = new Set(this.fonts.map((font) => font.family.toLowerCase()));

	override has(family: string): boolean {
		return this.familyNames(family).some((name) => this.#families.has(name));
	}
}
