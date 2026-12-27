import { visioSmallCapsRuns, type VisioTextRun } from 'ooxml-core/visio';

/**
 * Superscript and subscript as shares of the font size. Visio 16 takes both from the font
 * (`OS/2` `ySuperscriptYSize`, `ySuperscriptYOffset` and `ySubscriptYOffset`), which a browser
 * cannot read; these are the values of Arial and Segoe UI.
 */
const POSITION_SIZE = 0.65;
const SUPERSCRIPT_OFFSET = 0.477;
const SUBSCRIPT_OFFSET = 0.14;

/** Displayed font size: super- and subscript runs shrink. */
export const runDisplaySize = (run: VisioTextRun): number =>
	run.position ? run.fontSize * POSITION_SIZE : run.fontSize;

/** Baseline shift in text units, down-positive (the text group is y-down). */
export const runBaselineShift = (run: VisioTextRun): number =>
	run.position === 'superscript'
		? -run.fontSize * SUPERSCRIPT_OFFSET
		: run.position === 'subscript'
			? run.fontSize * SUBSCRIPT_OFFSET
			: 0;

/** Displayed characters for Char.Case; the stored text keeps its own case. */
export function runDisplayText(text: string, run: Pick<VisioTextRun, 'textCase'>): string {
	if (run.textCase === 'all-caps') return text.toUpperCase();
	if (run.textCase === 'initial-caps')
		return text.replace(/(^|[^\p{L}\p{N}'])(\p{Ll})/gu, (_, before: string, letter: string) => {
			return before + letter.toUpperCase();
		});
	return text;
}

/**
 * A small-caps run as Visio draws it: capitals, the lowercase letters of the text at 0.8 of the
 * size (`sizePx` is the share of the run's size). Nothing for another run.
 */
export const runSmallCaps = (text: string, run: Pick<VisioTextRun, 'textCase'>) =>
	run.textCase === 'small-caps' ? visioSmallCapsRuns(text, 1) : undefined;
