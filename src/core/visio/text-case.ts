import { visioSmallCapsRuns } from '../text/small-caps';
import type { VisioTextRun } from './model';

/** What is drawn for a piece of a run, at a share of the run's size. */
export interface VisioCasedPiece {
	text: string;
	scale: number;
}

/** Displayed characters for Char.Case; the stored text keeps its own case. */
export function visioDisplayText(text: string, { textCase }: Pick<VisioTextRun, 'textCase'>) {
	if (textCase === 'all-caps') return text.toUpperCase();
	if (textCase === 'initial-caps')
		return text.replace(/(^|[^\p{L}\p{N}'])(\p{Ll})/gu, (_, before: string, letter: string) => {
			return before + letter.toUpperCase();
		});
	return text;
}

/**
 * A run's text as Visio draws it: in its `Char.Case`, or in small caps as capitals, the lowercase
 * letters at 0.8 of the size. What is painted and what `TEXTWIDTH` measures both come from here.
 */
export const visioCasedPieces = (
	text: string,
	run: Pick<VisioTextRun, 'textCase'>,
): VisioCasedPiece[] =>
	run.textCase === 'small-caps'
		? visioSmallCapsRuns(text, 1).map((piece) => ({ text: piece.text, scale: piece.sizePx }))
		: [{ text: visioDisplayText(text, run), scale: 1 }];
