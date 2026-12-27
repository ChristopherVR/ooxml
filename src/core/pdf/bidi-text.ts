// A line of text whose parts run in different directions, measured and painted in display order.
import type { TextPiece } from '../text/bidi-runs';
import { visualBidiText, type BidiDirection } from '../text/bidi';
import { bidiLevels, firstStrongDirection } from '../text/bidi-levels';
import { textLevels, visualPieces } from '../text/bidi-runs';
import { needsBidi, withoutBidiControls } from '../text/bidi-scan';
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

/** Lays out the lines broken from `source`, given in their order. */
export function bidiPdfLines(
	source: string,
	base: BidiDirection,
	fonts: PdfFontSet,
): (line: string, style: StaticPdfTextStyle) => ReturnType<typeof bidiPdfText> {
	const levels = textLevels(source, base);
	let from = 0;
	return (text, style) => {
		const at = Math.max(from, source.indexOf(text, from));
		from = at + text.length;
		return bidiPdfText({ text, at }, style, fonts, levels);
	};
}

/** The painted width of a line of its own, with its Arabic letters joined, whatever its order. */
export const pdfLineWidth = (text: string, style: StaticPdfTextStyle, fonts: PdfFontSet): number =>
	needsBidi(text)
		? bidiPdfText({ text, at: 0 }, style, fonts, textLevels(text, 'ltr')).width
		: pdfTextPiece(text, style, fonts, false).width;

/**
 * `text` in the order it is drawn from left to right, for invisible text over a picture: readers
 * take glyphs in that order and put right-to-left words back into reading order themselves.
 */
export function visualPdfText(text: string): string {
	if (!needsBidi(text)) return text;
	const levels = bidiLevels(text, firstStrongDirection(text) ?? 'ltr');
	return visualPieces([{ text, at: 0 }], levels)
		.map((piece) => visualBidiText(withoutBidiControls(piece.text), piece.rtl ? 'rtl' : 'ltr'))
		.join('');
}
