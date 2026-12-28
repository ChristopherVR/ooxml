import type { VisioDocument, VisioShape } from 'ooxml-core/visio';
import { editSizeLimit } from 'ooxml-core/visio/ui';

/**
 * The shapes a page may have to be edited here. Every edit draws its page again, and the browser
 * frees what it drew before only later: while editing, a page of 20,000 plain shapes took about
 * 3.5 GB of memory in Chromium and one of 22,000 took 4 GB, on computers that often have 8 GB.
 */
export const EDIT_PAGE_SHAPES = 20_000;

/** An edit whose result could not be edited any more, nor undone. */
export const EDIT_TOO_LARGE =
	'With this change the drawing would be too large to edit here. It is unchanged.';
const tooManyShapes = (limit: number): string =>
	`With this change a page would have more than the ${limit} shapes that can be edited here. The drawing is unchanged.`;
/** The messages of `editedDocument`, which the viewer translates when it announces them. */
export const isEditTooLarge = (message: string): boolean => message.startsWith('With this change ');

/**
 * The document an edit made. One too large to be edited is refused, for its shapes, cells or
 * memory: shown, it would be read-only, and the edit that made it so could not be undone.
 */
export function editedDocument(document: VisioDocument, limit = EDIT_PAGE_SHAPES): VisioDocument {
	let message: string | undefined;
	if (editSizeLimit(document)) message = EDIT_TOO_LARGE;
	else if (editSizeLimit(limitEditedShapes(document, limit))) message = tooManyShapes(limit);
	if (message) throw Object.assign(new Error(message), { code: 'LIMIT_EDIT_SIZE' });
	return document;
}

/** The document, read-only with its reason when a page has more shapes than can be edited here. */
export function limitEditedShapes(
	document: VisioDocument,
	limit = EDIT_PAGE_SHAPES,
): VisioDocument {
	if (editSizeLimit(document)) return document;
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
