/**
 * Where Word draws a tab leader's characters (issues #396, #432, #440, #441 and #449), shared by
 * the PDF export and Print Layout so the two cannot drift. Word puts them on a grid of their
 * advance anchored at the page's left edge (each starts at a whole multiple of the advance), in the
 * cells that lie wholly between the text before the tab and the text after it, and works in its
 * 1/600 inch units. DOM-free.
 */
import { wordPdfPx } from '../pdf-export/pdf-units';
import type { LayoutFontSpec, TextMeasurer } from './measure';

const UNITS_PER_PX = 600 / 96;
/** A cell may overhang the text after the tab by this share of an advance, to absorb rounding. */
const END_TOLERANCE = 0.01;
const CHARACTERS: Record<string, string> = {
	dot: '.',
	hyphen: '-',
	underscore: '_',
	middleDot: '·',
};

export interface TabLeaderRun {
	text: string;
	/** The width the characters take, at Word's advance. */
	widthPx: number;
	/** The first character's left edge, from the paragraph's left edge. */
	xPx: number;
	/** Word's advance of one character (px). */
	advancePx: number;
}

/** The character a leader style repeats, `undefined` for a rule (heavy) or no leader. */
export const leaderCharacter = (leader: string | undefined): string | undefined =>
	leader === undefined ? undefined : CHARACTERS[leader];

/**
 * The characters of a `leader` tab that is `widthPx` wide and starts `xPx` from the left edge of
 * its paragraph, whose left edge is `paragraphLeftPx` from the page's (in the space the text is
 * drawn in: a text box's own origin is added by the caller). `textScalePercent` is the tab
 * character's `w:w`: Word narrows or widens each leader cell with it. `undefined` for a rule leader.
 */
export function tabLeaderRun(
	measurer: Pick<TextMeasurer, 'widthOf'>,
	leader: string,
	widthPx: number,
	font: LayoutFontSpec,
	paragraphLeftPx: number,
	xPx: number,
	previousTabStopPx = 0,
	textScalePercent = 100,
	characterSpacingPx = 0,
): TabLeaderRun | undefined {
	const character = CHARACTERS[leader];
	if (!character) return undefined;
	const left = paragraphLeftPx;
	// The advance at the drawn size (on the grid), a fraction from 0.46 rounded up: 25 units (3.00
	// pt) for an 11 pt bold Calibri period, 24.57 at 11.04 pt. Fitted to 977 lines of Calibri,
	// Arial, Cambria and Times, 8 to 72 pt, regular and bold: 0.459 rounds down, 0.461 up. The
	// character scale applies before that rounding: 21 units for an 11 pt Times period at 90%.
	// The tab's character spacing (`w:spacing`) widens or narrows every cell by itself rounded to
	// a whole unit: -0.2 pt takes 2 units off, +0.5 pt adds 4 (Calibri, Arial and Times, -1 to +2 pt).
	const advance = Math.max(
		1,
		(Math.floor(
			measurer.widthOf(character, { ...font, sizePx: wordPdfPx(font.sizePx) }) *
				(textScalePercent / 100) *
				UNITS_PER_PX +
				0.54,
		) || Math.round(font.sizePx * 1.75)) + Math.round(characterSpacingPx * UNITS_PER_PX),
	);
	// The tab starts at the paragraph's left rounded to the grid plus the text before it, rounded,
	// and the first cell is the first at or after it (276 lines: Calibri 8 to 24 pt and Arial 10 pt,
	// 1405 to 1440 twip margins, 0 to 40 twip indents).
	// The text after a plain tab starts at that stop rounded on the same device grid.
	const previousTabRows = previousTabStopPx * UNITS_PER_PX;
	const start = Math.round(
		Math.round(left * UNITS_PER_PX) +
			Math.round(previousTabRows) +
			(xPx * UNITS_PER_PX - previousTabRows),
	);
	const first = Math.ceil(start / advance);
	const last = Math.floor(((left + xPx + widthPx) * UNITS_PER_PX) / advance + END_TOLERANCE);
	const count = Math.max(0, last - first);
	return {
		text: character.repeat(count),
		widthPx: (count * advance) / UNITS_PER_PX,
		xPx: (first * advance) / UNITS_PER_PX - left,
		advancePx: advance / UNITS_PER_PX,
	};
}
