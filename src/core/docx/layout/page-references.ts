import { documentParagraphs } from '../cell-blocks';
import { fieldResultSpans } from '../field-result-spans';
import type { DocumentModel } from '../model';
import { pageReferenceBookmark } from '../page-reference-field';
import { textBoxBookmarks } from '../text-box-bookmarks';
import { pageNumbers, pageNumberValues, sectionPageCounts } from './page-fields';
import { PAGE_FIELD_NAMES } from '../page-field-result';
import { fieldName } from '../field-runs';
import { computedFields, type FieldPageLookup } from '../computed-fields';
import { printBlockPages } from './print-block-pages';
import type { LayoutResult } from './result';

/** The paragraph IDs of bookmarks referenced by unlocked, supported page fields. */
export function pageReferenceTargets(model: DocumentModel): ReadonlyMap<string, string> {
	const names = new Set<string>();
	const paragraphs = documentParagraphs(model.blocks);
	for (const paragraph of paragraphs) {
		for (const field of fieldResultSpans(paragraph.runs, { resultless: true })) {
			if (field.locked) continue;
			const name = pageReferenceBookmark(field.instr);
			if (name) names.add(name);
		}
	}
	const targets = new Map<string, string>();
	if (names.size) {
		for (const paragraph of paragraphs) {
			// A bookmark inside a text box takes the page of the paragraph that anchors the box.
			for (const name of [...(paragraph.bookmarks ?? []), ...textBoxBookmarks(paragraph)]) {
				const key = name.toLowerCase();
				if (names.delete(key)) targets.set(key, paragraph.id);
			}
		}
		// A bookmark whose start sits between blocks takes the page of the paragraph it opens.
		for (const [name, id] of model.blockBookmarks ?? []) {
			const key = name.toLowerCase();
			if (names.delete(key)) targets.set(key, id);
		}
	}
	return targets;
}

export function pageReferenceLabels(
	model: DocumentModel,
	targets: ReadonlyMap<string, string>,
	result: LayoutResult,
): ReadonlyMap<string, string> {
	const labels = pageNumbers(model, result.pages);
	const pageOf = printBlockPages(result);
	const references = new Map<string, string>();
	for (const [name, id] of targets) {
		const index = pageOf(id);
		if (index !== undefined) references.set(name, labels[index]!);
	}
	return references;
}

/**
 * Where each field of the body falls in `result`, for PAGE, NUMPAGES and SECTIONPAGES: the page
 * that holds a paragraph's source offset, its label and number, and the page counts.
 */
export function fieldPageLookup(model: DocumentModel, result: LayoutResult): FieldPageLookup {
	const values = pageNumberValues(model, result.pages);
	const labels = pageNumbers(model, result.pages);
	const counts = sectionPageCounts(result.pages);
	const pageOf = printBlockPages(result);
	return {
		numPages: result.pages.length,
		at(paragraphId, offset) {
			const index = pageOf(paragraphId, offset) ?? pageOf(paragraphId);
			const page = index === undefined ? undefined : result.pages[index];
			if (!page) return undefined;
			return {
				page: labels[index!]!,
				pageNumber: values[index!]!,
				sectionPages: counts.get(page.sectionIndex) ?? 1,
				section: page.sectionIndex + 1,
			};
		},
	};
}

/**
 * Whether `model`'s body holds an unlocked PAGE, NUMPAGES or SECTIONPAGES field: the layout then
 * paginates once more to draw their results, as Word's pagination updates them.
 */
export function hasBodyPageFields(model: DocumentModel): boolean {
	return documentParagraphs(model.blocks).some(
		(paragraph) =>
			paragraph.runs.some((run) => run.field || run.fieldChar) &&
			fieldResultSpans(paragraph.runs, { resultless: true }).some(
				(field) => !field.locked && PAGE_FIELD_NAMES.has(fieldName(field.instr)),
			),
	);
}

/**
 * What the body's page fields show with `pages`, as one string, to see when it settles; without
 * `pages`, the results they were saved with (and a locked field always shows its own).
 */
export function pageFieldTexts(model: DocumentModel, pages?: FieldPageLookup): string {
	const fields = pages && computedFields(model, { pages });
	const texts: string[] = [];
	for (const paragraph of documentParagraphs(model.blocks))
		for (const field of fieldResultSpans(paragraph.runs, { resultless: true }))
			if (PAGE_FIELD_NAMES.has(fieldName(field.instr))) {
				const saved = field.runs.map((index) => paragraph.runs[index]!.text).join('');
				texts.push(
					fields && !field.locked ? (fields.result(field, paragraph)?.text ?? saved) : saved,
				);
			}
	return texts.join('\u0000');
}
