/**
 * Where Word draws a tab leader's characters, loaded with the PDF export (issues #396, #432, #440
 * and #441). Word puts them on a grid of their advance anchored at the page's left edge (each
 * starts at a whole multiple of the advance), in the cells that lie wholly between the text before
 * the tab and the text after it, and works in its 1/600 inch units. DOM-free.
 */
import type { LayoutFontSpec, LayoutFragment } from '../layout/index';
import type { DocxPdfText } from './pdf-text';
import { wordPdfPx } from './pdf-units';

const UNITS_PER_PX = 600 / 96;
/** A cell may overhang the text after the tab by this share of an advance, to absorb rounding. */
const END_TOLERANCE = 0.01;
const CHARACTERS: Record<string, string> = { dot: '.', hyphen: '-', middleDot: '·' };

/**
 * The characters of `fragment`'s leader and where they go in the space `text` draws in, from `x`,
 * where the text before the tab ends. `undefined` for a rule leader.
 */
export function leaderRun(
	text: Pick<DocxPdfText, 'measurer' | 'originXPx' | 'paragraphXPx'>,
	fragment: LayoutFragment,
	font: LayoutFontSpec,
	x: number,
): { text: string; widthPx: number; xPx: number } | undefined {
	const character = CHARACTERS[fragment.leader!];
	if (!character) return undefined;
	const origin = text.originXPx;
	const left = text.paragraphXPx + origin;
	const page = x + origin;
	// The advance at the drawn size (on the grid), a fraction from 0.46 rounded up: 25 units (3.00
	// pt) for an 11 pt bold Calibri period, 24.57 at 11.04 pt. Fitted to 977 lines of Calibri,
	// Arial, Cambria and Times, 8 to 72 pt, regular and bold: 0.459 rounds down, 0.461 up.
	const advance =
		Math.floor(
			text.measurer.widthOf(character, { ...font, sizePx: wordPdfPx(font.sizePx) }) * UNITS_PER_PX +
				0.54,
		) || Math.round(font.sizePx * 1.75);
	// The tab starts at the paragraph's left rounded to the grid plus the text before it, rounded,
	// and the first cell is the first at or after it (276 lines: Calibri 8 to 24 pt and Arial 10 pt,
	// 1405 to 1440 twip margins, 0 to 40 twip indents).
	const start = Math.round(Math.round(left * UNITS_PER_PX) + (page - left) * UNITS_PER_PX);
	const first = Math.ceil(start / advance);
	const last = Math.floor(((page + fragment.widthPx) * UNITS_PER_PX) / advance + END_TOLERANCE);
	const count = Math.max(0, last - first);
	return {
		text: character.repeat(count),
		widthPx: (count * advance) / UNITS_PER_PX,
		xPx: (first * advance) / UNITS_PER_PX - origin,
	};
}
