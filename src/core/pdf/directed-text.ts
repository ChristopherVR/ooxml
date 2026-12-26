// Text that needs shaping or runs right to left, measured and painted with the fonts that write it:
// Arabic letters in their joined forms, the glyphs of a right-to-left run from its last character
// to its first, and brackets mirrored. Ordinary text goes through the writer's `staticPdfText`.

import { arabicForms, hasArabicLetters, type ArabicForm } from '../text/arabic-joining';
import { visualBidiText } from '../text/bidi';
import { withoutBidiControls } from '../text/bidi-scan';
import { arabicGlyphs } from '../text/truetype/arabic-glyphs';
import type { PdfEmbeddedFont, PdfFontSet } from './write/pdf-embedded-font';
import type { PdfVectorPage } from './write/pdf-vector';

/** What is needed of the writer, which the caller may load on demand. */
type PdfWriter = Pick<
	typeof import('./write/pdf-fonts'),
	'encodeWinAnsi' | 'pdfBaseFont' | 'pdfTextWidth'
>;

interface DirectedStyle {
	family: string;
	size: number;
	bold: boolean;
	italic: boolean;
}

/** Text without joiners, which shape their neighbours and draw nothing themselves. */
const JOINERS = /[\u200c\u200d]/;
const MARK = /\p{M}/u;

interface Piece {
	face: PdfEmbeddedFont | undefined;
	chars: string[];
	forms: (ArabicForm | undefined)[];
}

/** The characters of `chars` split where the font that writes them changes. */
function pieces(
	chars: readonly string[],
	style: DirectedStyle,
	fonts: PdfFontSet,
	writer: PdfWriter,
): Piece[] {
	const { family, bold, italic } = style;
	const text = chars.filter((char) => !JOINERS.test(char)).join('');
	const standard = !fonts.prefers(family) && writer.encodeWinAnsi(text) !== undefined;
	const whole = standard ? undefined : fonts.pick(family, bold, italic, text);
	const forms = arabicForms(chars);
	const out: Piece[] = [];
	for (const [index, char] of chars.entries()) {
		if (JOINERS.test(char)) continue;
		const last = out.at(-1);
		let face = whole;
		if (!standard && !whole) {
			// A mark stays with its letter, and a space or a sign with the text before it.
			face =
				last?.face && (MARK.test(char) || !/\p{L}/u.test(char)) && last.face.covers(char)
					? last.face
					: fonts.pick(family, bold, italic, char);
		}
		if (last && last.face === face) {
			last.chars.push(char);
			last.forms.push(forms[index]);
		} else out.push({ face, chars: [char], forms: [forms[index]] });
	}
	return out;
}

/** Whether `text` must be measured and painted here rather than by `staticPdfText`. */
export const needsDirectedText = (text: string, rtl: boolean): boolean =>
	rtl || hasArabicLetters(text);

/** Measures and paints `text`, one run of a line, read right to left when `rtl`. */
export function directedPdfText(
	writer: PdfWriter,
	text: string,
	style: DirectedStyle,
	fonts: PdfFontSet,
	rtl: boolean,
) {
	const { size } = style;
	const base = writer.pdfBaseFont(style.family, style.bold, style.italic);
	const visual = (char: string) => (rtl ? visualBidiText(char, 'rtl', true) : char);
	let missingGlyphs = false;
	const runs = pieces(Array.from(withoutBidiControls(text)), style, fonts, writer).map((piece) => {
		const { face } = piece;
		const chars = piece.chars.map(visual);
		if (!face) {
			const encoded = chars.map((char) => {
				const known = writer.encodeWinAnsi(char);
				if (known === undefined) missingGlyphs = true;
				return known ?? '?';
			});
			const shown = (rtl ? encoded.reverse() : encoded).join('');
			return {
				width: writer.pdfTextWidth(shown, base) * size,
				paint: (page: PdfVectorPage, x: number, y: number) => page.text(base, size, x, y, shown),
			};
		}
		const glyphs = arabicGlyphs(face.font, chars, piece.forms, (code) =>
			face.glyphOf(code === 0xa0 || code < 32 ? 32 : code),
		);
		if (rtl) glyphs.reverse();
		return {
			width: glyphs.reduce((sum, { glyph }) => sum + face.glyphWidth(glyph), 0) * size,
			paint: (page: PdfVectorPage, x: number, y: number) =>
				page.embeddedText(face, size, x, y, glyphs.map((cluster) => cluster.text).join(''), {
					glyphs,
				}),
		};
	});
	if (rtl) runs.reverse();
	return {
		width: runs.reduce((sum, run) => sum + run.width, 0),
		missingGlyphs,
		paint(page: PdfVectorPage, x: number, y: number) {
			for (const run of runs) {
				run.paint(page, x, y);
				x += run.width;
			}
		},
	};
}
