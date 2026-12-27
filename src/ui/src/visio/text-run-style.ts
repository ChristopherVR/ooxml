import type { VisioTextRun } from 'ooxml-core/visio';

/**
 * Superscript and subscript as shares of the font size. Visio 16 takes both from the font, which the
 * run knows for the fonts of Windows and Office; for any other these are the values of Arial.
 */
const POSITION_SIZE = 0.65;
const SUPERSCRIPT_OFFSET = 0.477;
const SUBSCRIPT_OFFSET = 0.14;

/** Displayed font size: super- and subscript runs shrink. */
export const runDisplaySize = (run: VisioTextRun): number =>
	run.position ? run.fontSize * (run.positionSize ?? POSITION_SIZE) : run.fontSize;

/** Baseline shift in text units, down-positive (the text group is y-down). */
export const runBaselineShift = (run: VisioTextRun): number =>
	run.position
		? -run.fontSize *
			(run.positionShift ??
				(run.position === 'superscript' ? SUPERSCRIPT_OFFSET : -SUBSCRIPT_OFFSET))
		: 0;
