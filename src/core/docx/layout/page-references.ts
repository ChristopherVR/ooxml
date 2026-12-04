import { documentParagraphs } from '../cell-blocks';
import { fieldResultSpans } from '../field-result-spans';
import type { DocumentModel } from '../model';
import { pageReferenceBookmark } from '../page-reference-field';
import { textBoxBookmarks } from '../text-box-bookmarks';
import { pageNumbers } from './page-fields';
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
