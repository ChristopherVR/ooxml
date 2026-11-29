import { PdfFontSet, type PdfFontFile } from './pdf-embedded-font';
import { encodeWinAnsi, pdfBaseFont, pdfTextWidth } from './pdf-fonts';
import type { PdfVectorPage } from './pdf-vector';

export interface StaticPdfFontOptions {
	fonts?: readonly PdfFontFile[];
	fontSubstitutions?: Readonly<Record<string, string>>;
	pdfA?: boolean;
}

export function staticPdfFonts(options: StaticPdfFontOptions): PdfFontSet {
	const substitutions = new Map(
		Object.entries(options.fontSubstitutions ?? {}).map(([family, face]) => [
			family.toLowerCase(),
			face,
		]),
	);
	return new PdfFontSet(options.fonts, {
		embedAll: options.pdfA === true,
		substitute: (family) => substitutions.get(family.trim().toLowerCase()),
	});
}

export interface StaticPdfTextStyle {
	family: string;
	size: number;
	bold?: boolean;
	italic?: boolean;
}

/** Measures and paints using the same embedded or standard font. */
export function staticPdfText(text: string, style: StaticPdfTextStyle, fonts: PdfFontSet) {
	const { family, size, bold = false, italic = false } = style;
	const winAnsi = encodeWinAnsi(text);
	const face =
		fonts.prefers(family) || winAnsi === undefined
			? fonts.pick(family, bold, italic, text)
			: undefined;
	const base = pdfBaseFont(family, bold, italic);
	const encoded = winAnsi ?? [...text].map((character) => encodeWinAnsi(character) ?? '?').join('');
	return {
		width: (face ? face.width(text) : pdfTextWidth(encoded, base)) * size,
		missingGlyphs: !face && winAnsi === undefined,
		paint(page: PdfVectorPage, x: number, y: number) {
			if (face) page.embeddedText(face, size, x, y, text);
			else page.text(base, size, x, y, encoded);
		},
	};
}

/** Wrap at whitespace, splitting an oversized word at Unicode character boundaries. */
export function wrapPdfText(
	text: string,
	width: number,
	measure: (text: string) => number,
): string[] {
	const out: string[] = [];
	for (const paragraph of text.split(/\r\n|\r|\n/)) {
		let line = '';
		for (const word of paragraph.match(/\S+\s*|\s+/gu) ?? []) {
			if (line && measure((line + word).trimEnd()) > width) {
				out.push(line.trimEnd());
				line = '';
			}
			if (measure(word.trimEnd()) <= width) {
				line += word;
				continue;
			}
			for (const character of word) {
				if (line && measure(line + character) > width) {
					out.push(line.trimEnd());
					line = '';
				}
				line += character;
			}
		}
		out.push(line.trimEnd());
	}
	return out;
}
