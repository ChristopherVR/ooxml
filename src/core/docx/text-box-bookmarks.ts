// Bookmarks inside the text boxes a paragraph anchors. Word finds them for REF and PAGEREF fields
// like any other bookmark, and a PAGEREF to one shows the page of the anchoring paragraph.
import { documentParagraphs } from './cell-blocks';
import type { Paragraph } from './model';

/** The bookmark names inside the text boxes of `paragraph`'s runs, nested text boxes included. */
export function textBoxBookmarks(paragraph: Paragraph): string[] {
	const names: string[] = [];
	for (const run of paragraph.runs) {
		const blocks = run.image?.textBoxContent?.blocks;
		if (!blocks?.length) continue;
		for (const inner of documentParagraphs(blocks))
			names.push(...(inner.bookmarks ?? []), ...textBoxBookmarks(inner));
	}
	return names;
}
