import type { Revision, TextRun } from '../docx/model';

/** Run checks the Word edit tools share, so each tool refuses the same runs. */

/** A run that is part of a field: a marker, its instruction, a result or a legacy form field. */
export const inField = (run: TextRun): boolean =>
	Boolean(run.field || run.fieldChar || run.formField) || run.fieldCode !== undefined;

/** A run of plain text: no field, picture, equation, note mark or pending tracked change. */
export const isOrdinaryRun = (run: TextRun): boolean =>
	!(
		run.equation ||
		run.image ||
		run.revision ||
		run.field ||
		run.fieldChar ||
		run.fieldCode !== undefined ||
		run.noteMark
	);

/** A run that is only a note reference or a page or column break: writing text to it is lost. */
export const holdsMark = (run: TextRun | undefined): boolean =>
	Boolean(run?.noteReference || run?.break);

/** `run` as a tracked deletion followed by `inserted` as a tracked insertion. */
export const trackedReplacement = (
	run: TextRun,
	inserted: TextRun,
	revise: (kind: 'insert' | 'delete') => Revision,
): TextRun[] => [
	{ ...run, revision: revise('delete') },
	{ ...structuredClone(inserted), revision: revise('insert') },
];

/** Makes revisions by `author`, all at the same moment, with ids of their own. */
export function revisionsBy(author: string, date: string) {
	let next = 0;
	return (kind: Revision['kind'], previous: Partial<Revision> = {}): Revision => ({
		kind,
		author,
		date: date.replace(/\.\d+Z$/u, 'Z'),
		id: `assistant-${next++}`,
		...previous,
	});
}
