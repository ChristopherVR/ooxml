import { PdfFontSet, type PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';

/** Word keeps the supplied fonts and substitutions fixed for one export. */
export class DocxPdfFontSet extends PdfFontSet {
	readonly #families = new Set(this.fonts.map((font) => font.family.toLowerCase()));
	readonly #rankings = new Map<string, PdfEmbeddedFont[]>();

	protected override rankCandidates(
		family: string,
		bold: boolean,
		italic: boolean,
	): PdfEmbeddedFont[] {
		const key = `${Number(bold) * 2 + Number(italic)}:${family}`;
		const cached = this.#rankings.get(key);
		if (cached) return cached;
		const ranked = super.rankCandidates(family, bold, italic);
		// Bound the retained lists when a document names many different families.
		if (this.#rankings.size === 64) this.#rankings.clear();
		this.#rankings.set(key, ranked);
		return ranked;
	}

	override has(family: string): boolean {
		return this.familyNames(family).some((name) => this.#families.has(name));
	}
}
