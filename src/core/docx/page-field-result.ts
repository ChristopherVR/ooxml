// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The results of the fields pagination gives: PAGE, NUMPAGES and SECTIONPAGES.
import { applyFieldFormat, parseFieldInstruction } from './field-format';
import { fieldName } from './field-runs';
import { reviewSourceLength } from './layout/review-display';
import type { Paragraph } from './model';

/** Where pagination put the body's fields: what PAGE, NUMPAGES and SECTIONPAGES show. */
export interface FieldPageLookup {
	numPages: number;
	/** The page holding source offset `offset` of a paragraph. */
	at(
		paragraphId: string,
		offset: number,
	): { page: string; pageNumber: number; sectionPages: number; section?: number } | undefined;
}

/** The source offset in `paragraph` of its run `index`. */
export function sourceOffset(paragraph: Paragraph, index: number): number {
	let offset = 0;
	for (const run of paragraph.runs.slice(0, index)) offset += reviewSourceLength(run);
	return offset;
}

/** What pagination gives a page field: the page's label and number, and the page counts. */
export interface PageFieldValues {
	/** The page's label in its section's page number format. */
	page: string;
	/** The page's number before that format, for a `\*` number format switch. */
	pageNumber?: number;
	numPages: string;
	sectionPages: string;
}

/** The fields whose results come from pagination. */
export const PAGE_FIELD_NAMES: ReadonlySet<string> = new Set(['PAGE', 'NUMPAGES', 'SECTIONPAGES']);

/**
 * A PAGE, NUMPAGES or SECTIONPAGES result: PAGE in its section's page number format unless a
 * `\*` number format (`\* roman`, `\* ArabicDash`...) asks for another, as Word draws them; text
 * case formats apply to the result. Undefined for another field, or a switch not evaluated here.
 */
export function pageFieldResult(instr: string, values: PageFieldValues): string | undefined {
	const name = fieldName(instr);
	if (!PAGE_FIELD_NAMES.has(name)) return undefined;
	const parsed = parseFieldInstruction(instr);
	const numbered = parsed?.format.steps.some((step) => step.kind === 'number');
	const value =
		name === 'PAGE'
			? numbered && values.pageNumber !== undefined
				? String(values.pageNumber)
				: values.page
			: name === 'NUMPAGES'
				? values.numPages
				: values.sectionPages;
	return parsed ? applyFieldFormat(value, parsed.format) : value;
}
