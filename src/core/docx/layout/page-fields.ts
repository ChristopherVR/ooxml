import type { DocumentModel, HeaderFooterContent, HeaderFooterSlots, TextRun } from '../model';
import { formatNoteNumber } from '../notes';
import { fieldName } from '../field-runs';
import { isFieldLocked } from '../field-lock';
import { dateFieldResult } from '../field-date';
import type { LayoutPageBox } from './result';
import { fieldResultSpans } from '../field-result-spans';
import { pageFieldResult } from '../page-field-result';

export { PAGE_FIELD_NAMES, pageFieldResult } from '../page-field-result';

export interface PageFieldContext {
	page: string;
	/** The page's number before its section's number format, for a `\*` number format. */
	pageNumber?: number;
	numPages: string;
	sectionPages: string;
	/** DATE and TIME fields update to the pagination time. */
	now?: Date;
	/** The effective language of the result run, including its enclosing paragraph style. */
	languageOf?: (run: TextRun) => string | undefined;
}

/** Recalculate page/date fields; other fields retain their saved result. */
export function fieldDisplayText(run: TextRun, values: PageFieldContext): string {
	if (!run.field || isFieldLocked(run)) return run.text;
	const name = fieldName(run.field.instr);
	const page = pageFieldResult(run.field.instr, values);
	if (page !== undefined) return page;
	if (name === 'DATE' || name === 'TIME')
		return dateFieldResult(
			name,
			run.field.instr,
			values.now ?? new Date(),
			values.languageOf?.(run) ?? run.language,
		);
	return run.text;
}

/**
 * Word 16 shows a MERGEFIELD in a header or footer of a document that is not a mail merge main
 * document (no `w:mailMerge` in its settings) as its field name in chevrons, «Name», rather than
 * its saved result; the body keeps the result. `runs` with those results replaced, or `runs`.
 */
export function mergeFieldPlaceholders(runs: TextRun[]): TextRun[] {
	let out = runs;
	for (const span of fieldResultSpans(runs)) {
		if (span.locked || span.removed || !span.runs.length) continue;
		// The field's name, quoted or not, as Word shows it.
		const match = /^\s*MERGEFIELD\s+(?:"([^"]*)"|([^\s"\\]+))/i.exec(span.instr);
		const name = match?.[1] ?? match?.[2];
		if (name === undefined) continue;
		if (out === runs) out = [...runs];
		span.runs.forEach((at, index) => {
			out[at] = { ...out[at]!, text: index === 0 ? `«${name}»` : '' };
		});
	}
	return out;
}

/** Numeric page values, before formatting as Roman, letter or decimal labels. */
export function pageNumberValues(model: DocumentModel, pages: LayoutPageBox[]): number[] {
	const sharedStarts = new Map<number, number>();
	const seen = new Set<number>();
	for (const page of pages)
		for (const index of page.sectionIndices ?? [page.sectionIndex]) {
			if (!seen.has(index) && index !== page.sectionIndex) sharedStarts.set(index, page.index);
			seen.add(index);
		}
	let previous = 0;
	return pages.map((page) => {
		const start = model.sections?.[page.sectionIndex]?.pageNumbering?.start;
		// With distinct odd/even headers, native Word aligns a restart's parity with the
		// shared physical starting page, decrementing an even start on an odd page.
		const sharedPage = sharedStarts.get(page.sectionIndex);
		const offset =
			model.evenAndOddHeaders &&
			sharedPage !== undefined &&
			start !== undefined &&
			start % 2 !== (sharedPage + 1) % 2
				? 1
				: 0;
		const value = start === undefined ? previous + 1 : start + page.pageInSection - offset;
		previous = value;
		for (const index of page.sectionIndices ?? []) {
			if (index === page.sectionIndex) continue;
			const restart = model.sections?.[index]?.pageNumbering?.start;
			if (restart !== undefined)
				previous =
					restart - (model.evenAndOddHeaders && restart % 2 !== (page.index + 1) % 2 ? 1 : 0);
		}
		return value;
	});
}

/** Word page labels, honoring each section's restart and number format. */
export function pageNumbers(model: DocumentModel, pages: LayoutPageBox[]): string[] {
	return pageNumberValues(model, pages).map((value, index) =>
		formatNoteNumber(
			value,
			model.sections?.[pages[index]!.sectionIndex]?.pageNumbering?.format ?? 'decimal',
		),
	);
}

/** Physical pages occupied by each section, including shared continuous-section pages. */
export function sectionPageCounts(pages: LayoutPageBox[]): ReadonlyMap<number, number> {
	const counts = new Map<number, number>();
	for (const page of pages)
		for (const index of page.sectionIndices ?? [page.sectionIndex])
			counts.set(index, (counts.get(index) ?? 0) + 1);
	return counts;
}

/** The first/even/default slot a page's header and footer come from. */
export function headerFooterSlotForPage(
	model: DocumentModel,
	page: LayoutPageBox,
	pageNumber: number,
): keyof HeaderFooterSlots {
	const section = model.sections?.[page.sectionIndex];
	return page.pageInSection === 0 && section?.titlePage
		? 'first'
		: model.evenAndOddHeaders && pageNumber % 2 === 0
			? 'even'
			: 'default';
}

/** Resolve first/even/default header or footer slots, inheriting missing slots by section. */
export function headerFooterForPage(
	model: DocumentModel,
	page: LayoutPageBox,
	pageNumber: number,
	kind: 'headers' | 'footers',
): HeaderFooterContent | undefined {
	const sections = model.sections ?? [];
	const section = sections[page.sectionIndex];
	if (!section) return undefined;
	const slot = headerFooterSlotForPage(model, page, pageNumber);
	for (let index = page.sectionIndex; index >= 0; index--) {
		const content = sections[index]?.[kind]?.[slot];
		if (content) return content;
	}
	return undefined;
}
