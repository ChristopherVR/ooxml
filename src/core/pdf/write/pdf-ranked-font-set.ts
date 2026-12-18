import { PdfFontSet, type PdfEmbeddedFont } from './pdf-embedded-font';

/**
 * A font set whose supplied fonts and substitutions stay fixed for one export: the candidates for
 * a family and style are ranked once, then reused for each piece of text.
 */
export class RankedPdfFontSet extends PdfFontSet {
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
}
