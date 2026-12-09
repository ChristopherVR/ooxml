import type { TextRun } from '../docx/model';

/** Run checks the Word edit tools share, so each tool refuses the same runs. */

/** A run that is part of a field: a marker, its instruction, a result or a legacy form field. */
export const inField = (run: TextRun): boolean =>
	Boolean(run.field || run.fieldChar || run.formField) || run.fieldCode !== undefined;

/** A run already in a wrapper: a content control (its own or one around it) or a hyperlink. */
export const wrapped = (run: TextRun): boolean =>
	Boolean(run.link || run.contentControl || run.outerContentControls?.length);
