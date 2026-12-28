import { isEastAsianChar } from '../../text/east-asian';
import type { VisioLetterLines, VisioText, VisioTextRun } from '../model';
import { HANGUL, letterLinePieces } from '../run-measures';
import { countLetters, countSpaces, type VisioLinePart } from './line-parts';
import { runBaselineShift, runDisplaySize } from './run-position';

type Measure = (text: string, run: VisioTextRun) => number;

/**
 * The text of a vertical block as a horizontal one: its box turned back a quarter, so that the line
 * starts at the top margin and the first line is at the right one. A point (x, y) of that box, from
 * its top left, is at (width - y, x) of the real one.
 */
export const visioVerticalFrame = (text: VisioText): VisioText => {
	const { left, right, top, bottom } = text.margins;
	return {
		...text,
		width: text.height,
		height: text.width,
		margins: { left: top, right: bottom, top: right, bottom: left },
	};
};

/** What stands upright in any font, with the full-width, Chinese, Japanese and Korean characters. */
const UPRIGHT = /[\u203b\u2025]/;
/** Half-width katakana and Hangul: turned like Latin letters. */
const HALF_WIDTH = /[\uff61-\uffdc]/;
/** Symbols that stand upright only in a font with vertical metrics. */
const UPRIGHT_SYMBOLS =
	/[\u2010\u2014-\u2016\u2018\u2019\u201c\u201d\u2020-\u2022\u2026\u2032\u2033\u2103\u2460-\u2473\u25a0\u25a1\u25b2\u25b3\u25bc\u25bd\u25c6\u25c7\u25cb\u25ce\u25cf\u2600\u2605\u2606\u260e\u2640\u2642\u266a\u266d]/;
const MARK = /^\p{M}$/u;

/** Where an upright character is in a font whose vertical metrics are not known, by font size. */
const UPRIGHT_CELL = { left: 0.5, baseline: 0.859, cell: 1 };
/** Hangul, in whatever font the text is. */
const HANGUL_CELL = { left: 0.5, baseline: 0.8, cell: 1.0625 };

/** Letters of a run that are drawn alike in vertical text. */
export interface VisioVerticalPiece {
	text: string;
	lines: VisioLetterLines;
	/** The cell of each character where they stand upright; other letters are turned with the line. */
	upright?: { left: number; baseline: number; cell: number };
	/** Whether the font can have forms for vertical text, which turned letters (arrows) take too. */
	forms?: boolean;
}

/** The parts of a run that stand upright in vertical text, and those that are turned. */
export function verticalPieces(run: VisioTextRun): VisioVerticalPiece[] {
	const asian = run.letterLines?.[7] !== undefined;
	const pieces: VisioVerticalPiece[] = [];
	for (const { text, lines } of letterLinePieces(run)) {
		const [, , , , , , , left, baseline, cell] = lines;
		const own =
			left === undefined || baseline === undefined || cell === undefined
				? UPRIGHT_CELL
				: { left, baseline, cell };
		let last: VisioVerticalPiece | undefined;
		for (const char of text) {
			const stands =
				(isEastAsianChar(char) && !HALF_WIDTH.test(char)) ||
				UPRIGHT.test(char) ||
				(asian && UPRIGHT_SYMBOLS.test(char));
			const upright = !stands ? undefined : HANGUL.test(char) ? HANGUL_CELL : own;
			if (last && (MARK.test(char) || last.upright === upright)) last.text += char;
			else
				pieces.push(
					(last = {
						text: char,
						lines,
						...(upright && { upright }),
						...(asian && { forms: true }),
					}),
				);
		}
	}
	return pieces;
}

/** How long text is along a vertical line: upright characters take their cells. */
export const visioVerticalMeasure =
	(measure: Measure): Measure =>
	(text, run) =>
		verticalPieces({ ...run, text }).reduce((sum, piece) => {
			if (!piece.upright) return sum + measure(piece.text, run);
			const cell = piece.upright.cell * runDisplaySize(run) * (run.fontScale ?? 1);
			return sum + countLetters([piece]) * Math.max(0, cell + (run.letterSpacing ?? 0));
		}, 0);

/** A piece of a part of a vertical line, in the turned box: `x` along the line, `y` from its middle. */
export interface VisioVerticalLetters extends VisioVerticalPiece {
	run: VisioTextRun;
	x: number;
	/** The baseline of turned letters, or the left edge of upright ones. */
	y: number;
	/** From one upright character to the next, and from their top to the baseline. */
	step: number;
	baseline: number;
}

/** Where the letters of a part of a line are; one that runs from the right has no upright ones. */
export function visioVerticalLetters(
	part: Omit<VisioLinePart, 'last'>,
	measure: Measure,
): VisioVerticalLetters[] {
	const placed: VisioVerticalLetters[] = [];
	let x = part.x;
	for (const run of part.runs) {
		const size = runDisplaySize(run);
		for (const piece of verticalPieces(run)) {
			const { upright, lines } = piece;
			const count = countLetters([piece]);
			const wider = part.wordSpacing * countSpaces([piece]) + part.letterSpacing * count;
			const length = measure(piece.text, run) + wider;
			placed.push({
				...piece,
				run,
				x,
				y: runBaselineShift(run) + (upright?.left ?? lines[5]) * size,
				step: length / Math.max(1, count),
				baseline: (upright?.baseline ?? 0) * size * part.scale,
			});
			x += length;
		}
	}
	return placed;
}
