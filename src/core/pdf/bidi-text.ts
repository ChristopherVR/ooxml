// A line of text whose parts run in different directions, measured and painted in display order.
import type { TextPiece } from '../text/bidi-runs';
import { visualPieces } from '../text/bidi-runs';
import { withoutBidiControls } from '../text/bidi-scan';
import { directedPdfText, needsDirectedText } from './directed-text';
import type { PdfFontSet } from './write/pdf-embedded-font';
import { encodeWinAnsi, pdfBaseFont, pdfTextWidth } from './write/pdf-fonts';
import { staticPdfText, type StaticPdfTextStyle } from './write/pdf-static-text';
import type { PdfVectorPage } from './write/pdf-vector';

const WRITER = { encodeWinAnsi, pdfBaseFont, pdfTextWidth };

/** Text of one direction, as `visualPieces` gives it. */
export function pdfTextPiece(
	text: string,
	style: StaticPdfTextStyle,
	fonts: PdfFontSet,
	rtl: boolean,
) {
	const { family, size, bold = false, italic = false } = style;
	return needsDirectedText(text, rtl)
		? directedPdfText(WRITER, text, { family, size, bold, italic }, fonts, rtl)
		: staticPdfText(withoutBidiControls(text), style, fonts);
}

/** A line in one font; `levels` are those of the text it was broken from (`textLevels`). */
export function bidiPdfText(
	line: TextPiece,
	style: StaticPdfTextStyle,
	fonts: PdfFontSet,
	levels: Uint8Array,
) {
	const parts = visualPieces([line], levels).map(({ text, rtl }) =>
		pdfTextPiece(text, style, fonts, rtl),
	);
	return {
		width: parts.reduce((sum, { width }) => sum + width, 0),
		missingGlyphs: parts.some(({ missingGlyphs }) => missingGlyphs),
		paint(page: PdfVectorPage, x: number, y: number) {
			for (const part of parts) {
				part.paint(page, x, y);
				x += part.width;
			}
		},
	};
}
