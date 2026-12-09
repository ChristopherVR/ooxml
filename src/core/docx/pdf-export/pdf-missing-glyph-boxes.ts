/**
 * Text in the standard Symbol font that has codes with no glyph: each of those is drawn as the
 * font's missing-glyph box (an outlined rectangle), the rest as usual, all fitted to the width the
 * layout gave the fragment. Kept apart from `pdf-text.ts` and loaded with the symbol tables, since
 * only a symbol font's text without its file needs it. DOM-free.
 */
import type { LayoutFontSpec, LayoutFragment, TextMeasurer } from '../layout/index';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { PdfFontSet } from '../../pdf/write/pdf-embedded-font';
import type { DocxPdfSymbolTables } from './pdf-text';
import { isSymbolEncodedFont } from '../../text/index';
import type { SymbolMissingGlyph } from '../../text/symbol-fonts';
import { wordDefaultFamily } from '../word-default-faces';

/** The private-use characters (U+E000..U+F8FF), which no text font covers: Word draws glyph 0. */
const PRIVATE_USE = /^[-]$/u;

/**
 * Glyph 0 of the common text fonts, in em, as numbers only (never outlines): Word 16 draws it as
 * an image of the font's own box, measured from its PDFs of U+E000 and U+F028 at 24 and 72 pt (the
 * advance, the box's left edge, width, bottom and height, and its wall). Calibri, Cambria and
 * Aptos also draw a question mark inside the box (`QUESTION_MARKS`). Georgia, Verdana and
 * Tahoma take the advance and box Word wrote for them, which are not their own .notdef.
 */
const TEXT_BOXES: Readonly<Record<string, SymbolMissingGlyph>> = {
	calibri: { advance: 0.5067, left: 0.0217, width: 0.4633, height: 0.6315, wall: 0.045 },
	cambria: { advance: 0.6583, left: 0.0933, width: 0.4717, height: 0.6665, wall: 0.0475 },
	arial: { advance: 0.75, left: 0.125, width: 0.5, height: 0.625, wall: 0.015 },
	'times new roman': { advance: 0.7783, left: 0.14, width: 0.4983, height: 0.625, wall: 0.015 },
	'segoe ui': { advance: 0.645, left: 0.105, width: 0.54, height: 0.535, wall: 0.065 },
	aptos: { advance: 0.4717, left: 0, width: 0.4717, height: 0.6569, wall: 0.034, bottom: 0.0713 },
	'courier new': { advance: 0.6, left: 0.05, width: 0.5017, height: 0.625, wall: 0.015 },
	georgia: { advance: 1, left: 0.125, width: 0.75, height: 0.75, wall: 0.065 },
	verdana: { advance: 1, left: 0.125, width: 0.75, height: 0.75, wall: 0.065 },
	tahoma: { advance: 1, left: 0.105, width: 0.54, height: 0.535, wall: 0.065 },
};
/**
 * The question mark Word draws inside the box of Calibri, Cambria and Aptos: the ink's left, right,
 * bottom and top in em, from the baseline, measured from the components of the soft mask in
 * Word 16's PDFs of U+E000 at 72 pt (numbers only; the shape is the font's own, which is not
 * reproduced). It is drawn here with the standard Helvetica question mark, scaled to that ink.
 * Keyed by the box, which another family can stand in for (a missing symbol font, #734).
 */
const QUESTION_MARKS = new Map<SymbolMissingGlyph, readonly [number, number, number, number]>([
	[TEXT_BOXES['calibri']!, [0.1383, 0.375, 0.0964, 0.5381]],
	[TEXT_BOXES['cambria']!, [0.1967, 0.4517, 0.1047, 0.5581]],
	[TEXT_BOXES['aptos']!, [0.095, 0.375, 0.1797, 0.6231]],
]);
/** Helvetica's question mark (its AFM `B 56 0 492 727`): the ink's left, right, bottom, top in em. */
const HELVETICA_QUESTION = [0.056, 0.492, 0, 0.727] as const;

/** The box of a font that has no measurement here: Arial's, the plain box. */
const DEFAULT_BOX = TEXT_BOXES['arial']!;

/**
 * The missing-glyph lookup for `family`, or `undefined` when none applies: a symbol font's codes
 * without a glyph, or, for a text font that has no file in `fonts`, a private-use character
 * (drawn as that font's glyph 0, #430). A font Word neither has nor knows, such as a missing
 * symbol font (ZapfDingbats), draws the glyph 0 of the face Word puts in its place (#734).
 */
export function missingGlyphOf(
	{ family, bold = false, italic = false, fallback }: LayoutFontSpec,
	symbols: DocxPdfSymbolTables,
	fonts: PdfFontSet,
	text: string,
): ((family: string, char: string) => SymbolMissingGlyph | undefined) | undefined {
	const box = (name: string) =>
		TEXT_BOXES[name.toLowerCase()] ??
		TEXT_BOXES[wordDefaultFamily(name, fallback)?.toLowerCase() ?? ''] ??
		DEFAULT_BOX;
	const lookup = isSymbolEncodedFont(family)
		? symbols.symbolMissingGlyph
		: fonts.has(family)
			? undefined
			: (name: string, char: string) => (PRIVATE_USE.test(char) ? box(name) : undefined);
	return lookup &&
		[...text].some((char) => lookup(family, char)) &&
		!fonts.pick(family, bold, italic, text)
		? lookup
		: undefined;
}

/** Draws `text` in pieces: `drawText(piece, left, widthPx, gapPx)` writes one that has a glyph. */
export function drawWithMissingGlyphs(
	page: PdfVectorPage,
	text: string,
	font: LayoutFontSpec,
	x: number,
	y: number,
	fragment: LayoutFragment,
	gapPx: number,
	missingOf: (family: string, char: string) => SymbolMissingGlyph | undefined,
	measurer: TextMeasurer,
	drawText: (piece: string, left: number, widthPx: number, gapPx: number) => void,
): void {
	const parts: { text: string; missing: SymbolMissingGlyph | undefined; width: number }[] = [];
	for (const char of text) {
		const missing = missingOf(font.family, char);
		const last = parts[parts.length - 1];
		if (last && last.missing === missing) last.text += char;
		else parts.push({ text: char, missing, width: 0 });
	}
	for (const part of parts) {
		part.width = part.missing
			? [...part.text].length * font.sizePx * part.missing.advance
			: measurer.widthOf(part.text, font);
	}
	const natural = parts.reduce((sum, part) => sum + part.width, 0);
	if (natural <= 0) return;
	let left = x;
	for (const [index, part] of parts.entries()) {
		const widthPx = (fragment.widthPx * part.width) / natural;
		if (part.missing) {
			const count = [...part.text].length;
			for (let at = 0; at < count; at++) {
				const shape = part.missing;
				// The font's own proportions, stretched with the fragment to the width it was given.
				const stretch = widthPx / count / (shape.advance * font.sizePx);
				const em = font.sizePx;
				const cell = left + at * (widthPx / count);
				const boxLeft = cell + shape.left * em * stretch;
				const boxWidth = shape.width * em * stretch;
				const height = shape.height * em;
				const wall = shape.wall * em;
				const wallX = wall * stretch;
				const top = y - (shape.bottom ?? 0) * em - height;
				// The character stays extractable as itself, as in Word's PDF (#447).
				const actual = [...part.text][at]!.codePointAt(0)!.toString(16).padStart(4, '0');
				page.op(`/Span <</ActualText <FEFF${actual}>>> BDC`);
				page.rect(boxLeft, top, boxWidth, height);
				page.rect(boxLeft + wallX, top + wall, boxWidth - 2 * wallX, height - 2 * wall);
				page.op('f*');
				const mark = QUESTION_MARKS.get(shape);
				if (mark) {
					// Helvetica's question mark, stretched (`Tz`) and sized to the ink Word measured.
					const [markLeft, markRight, markBottom, markTop] = mark;
					const [hl, hr, , ht] = HELVETICA_QUESTION;
					const size = ((markTop - markBottom) * em) / ht;
					const scale = ((markRight - markLeft) * em * stretch) / ((hr - hl) * size);
					const origin = cell + markLeft * em * stretch - hl * size * scale;
					page.text('Helvetica', size, origin, y - markBottom * em, '?', { scale: scale * 100 });
				}
				page.op('EMC');
			}
		} else {
			drawText(part.text, left, widthPx, index === parts.length - 1 ? gapPx : 0);
		}
		left += widthPx;
	}
}
