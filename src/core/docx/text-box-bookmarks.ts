// Bookmarks inside the text boxes and group shapes a paragraph anchors. Word finds them for
// REF and PAGEREF fields like any other bookmark, and a PAGEREF to one shows the page of the
// anchoring paragraph.
import { documentParagraphs } from './cell-blocks';
import type { InlineImage, Paragraph } from './model';

/** A drawing or a member of a group: what both can hold text in. */
export type TextFrame = Pick<InlineImage, 'textBoxContent' | 'shape'>;

function frameBookmarks({ textBoxContent, shape }: TextFrame): string[] {
	return [
		...documentParagraphs(textBoxContent?.blocks ?? []).flatMap((inner) => [
			// A bookmark that starts between two blocks of the box is only in the anchors.
			...new Set([
				...(inner.bookmarks ?? []),
				...(inner.bookmarkAnchors?.anchors ?? [])
					.filter(({ edge, block }) => block && edge === 'start')
					.map(({ name }) => name),
			]),
			...textBoxBookmarks(inner),
		]),
		...(shape?.groupChildren ?? []).flatMap(frameBookmarks),
	];
}

/** The bookmark names inside the text boxes and group shapes of `paragraph`'s runs, nested included. */
export const textBoxBookmarks = (paragraph: Paragraph): string[] =>
	paragraph.runs.flatMap(({ image }) => (image ? frameBookmarks(image) : []));
