import type { VisioTextRun } from 'ooxml-core/visio';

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
