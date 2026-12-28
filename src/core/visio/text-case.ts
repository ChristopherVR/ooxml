import { visioSmallCapsRuns } from '../text/small-caps';
import type { VisioTextField, VisioTextRun } from './model';

/** What is drawn for a piece of a run, at a share of the run's size. */
export interface VisioCasedPiece {
	text: string;
	scale: number;
}

/**
 * What Visio starts a word after (`initial-capitals-native.md`): spaces, breaks, and a few marks. Not
 * after a full stop, a slash, a bracket or a quotation mark.
 */
const WORD_STARTS =
	/[\t-\r \u00a0\u00ad\u2000-\u200b\u2028\u2029\u202f\u205f\u3000!\-?|}！－？｜｝]/;

/** Capitals where a word starts in a text after `before`, or where `starts` says so; as long as it. */
const initialCaps = (text: string, before = '', starts = (_at: number) => false): string =>
	text.replace(/\p{Ll}/gu, (letter, at: number) => {
		const capital = letter.toUpperCase();
		const previous = at ? text[at - 1]! : before;
		return (starts(at) || !previous || WORD_STARTS.test(previous)) &&
			capital.length === letter.length
			? capital
			: letter;
	});

/**
 * Runs with their initial capitals set, for a layout that cuts them. Visio looks for words in the
 * whole text, whatever the format of the letter before; the text after a field starts a word.
 */
export function withInitialCaps(
	runs: readonly VisioTextRun[],
	fields: readonly VisioTextField[] = [],
): readonly VisioTextRun[] {
	if (!runs.some((run) => run.textCase === 'initial-caps')) return runs;
	const ends = new Set(fields.map((field) => field.end));
	let start = 0,
		before = '';
	return runs.map((run) => {
		const from = start,
			previous = before;
		start += run.text.length;
		before = run.text.at(-1) ?? before;
		if (run.textCase !== 'initial-caps') return run;
		const { textCase: _, ...plain } = run;
		return { ...plain, text: initialCaps(run.text, previous, (at) => ends.has(from + at)) };
	});
}

/** Displayed characters for Char.Case; the stored text keeps its own case. */
export function visioDisplayText(text: string, { textCase }: Pick<VisioTextRun, 'textCase'>) {
	if (textCase === 'all-caps') return text.toUpperCase();
	if (textCase === 'initial-caps') return initialCaps(text);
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
