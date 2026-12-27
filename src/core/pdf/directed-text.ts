// Text that needs shaping or runs right to left, measured and painted with the fonts that write it:
// Arabic letters in their joined forms, the glyphs of a right-to-left run from its last character
// to its first, and brackets mirrored. Ordinary text goes through the writer's `staticPdfText`.

import { arabicForms, hasArabicLetters, type ArabicForm } from '../text/arabic-joining';
import { visualBidiText } from '../text/bidi';
import { withoutBidiControls } from '../text/bidi-scan';
import { arabicGlyphs } from '../text/truetype/arabic-glyphs';
import type { FontGlyphCluster } from '../text/truetype/glyph-substitution';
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
	writer: Pick<PdfWriter, 'encodeWinAnsi'>,
	forms: readonly (ArabicForm | undefined)[],
): Piece[] {
	const { family, bold, italic } = style;
	const text = chars.filter((char) => !JOINERS.test(char)).join('');
	const standard = !fonts.prefers(family) && writer.encodeWinAnsi(text) !== undefined;
	const whole = standard ? undefined : fonts.pick(family, bold, italic, text);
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

/** Part of a run in one font, in the order it is drawn. */
export interface DirectedRun {
	/** `undefined` for text of a standard font, or that no font has. */
	face: PdfEmbeddedFont | undefined;
	/** The characters from left to right, brackets mirrored. */
	text: string;
	/** The glyphs of an embedded font, with the characters each stands for. */
	glyphs?: FontGlyphCluster[];
}

/**
 * `text`, one run of a line, as it is drawn from left to right. `forms` are those of its characters
 * (direction marks left out), for letters that join to text beside the run.
 */
export function directedRuns(
	writer: Pick<PdfWriter, 'encodeWinAnsi'>,
	text: string,
	style: DirectedStyle,
	fonts: PdfFontSet,
	rtl: boolean,
	forms?: readonly (ArabicForm | undefined)[],
): DirectedRun[] {
	const visual = (char: string) => (rtl ? visualBidiText(char, 'rtl', true) : char);
	const source = Array.from(withoutBidiControls(text));
	const runs = pieces(source, style, fonts, writer, forms ?? arabicForms(source)).map(
		(piece): DirectedRun => {
			const { face } = piece;
			const chars = piece.chars.map(visual);
			if (!face) return { face, text: (rtl ? chars.reverse() : chars).join('') };
			const glyphs = arabicGlyphs(face.font, chars, piece.forms, (code) =>
				face.glyphOf(code === 0xa0 || code < 32 ? 32 : code),
			);
			if (rtl) glyphs.reverse();
			return { face, text: glyphs.map((cluster) => cluster.text).join(''), glyphs };
		},
	);
	return rtl ? runs.reverse() : runs;
}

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
	let missingGlyphs = false;
	const runs = directedRuns(writer, text, style, fonts, rtl).map(({ face, text, glyphs }) => {
		if (!face || !glyphs) {
			const shown = Array.from(text, (char) => {
				const known = writer.encodeWinAnsi(char);
				if (known === undefined) missingGlyphs = true;
				return known ?? '?';
			}).join('');
			return {
				width: writer.pdfTextWidth(shown, base) * size,
				paint: (page: PdfVectorPage, x: number, y: number) => page.text(base, size, x, y, shown),
			};
		}
		return {
			width: glyphs.reduce((sum, { glyph }) => sum + face.glyphWidth(glyph), 0) * size,
			paint: (page: PdfVectorPage, x: number, y: number) =>
				page.embeddedText(face, size, x, y, text, { glyphs }),
		};
	});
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
