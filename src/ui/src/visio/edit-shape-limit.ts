import type { VisioDocument, VisioShape } from 'ooxml-core/visio';

/**
 * The shapes a page may have to be edited here. Every edit draws its page again, and the browser
 * frees what it drew before only later: while editing, a page of 20,000 plain shapes took 3 GB of
 * memory in Chromium and one of 22,000 took 4 GB, on computers that often have 8 GB.
 */
export const EDIT_PAGE_SHAPES = 20_000;

/** The document, read-only with its reason when a page has more shapes than can be edited here. */
export function limitEditedShapes(
	document: VisioDocument,
	limit = EDIT_PAGE_SHAPES,
): VisioDocument {
	if (document.diagnostics.some(({ code }) => code === 'edit-size-limit')) return document;
	for (const page of document.pages) {
		let shapes = 0;
		const pending: (readonly VisioShape[])[] = [page.shapes];
		for (let list = pending.pop(); list; list = pending.pop()) {
			shapes += list.length;
			for (const { children } of list) if (children.length) pending.push(children);
		}
		if (shapes <= limit) continue;
		const message = `This drawing is too large to edit here: a page has ${shapes} shapes, more than the ${limit} that can be edited.`;
		return {
			...document,
			diagnostics: [
				...document.diagnostics,
				{ code: 'edit-size-limit', severity: 'info', message },
			],
		};
	}
	return document;
}
