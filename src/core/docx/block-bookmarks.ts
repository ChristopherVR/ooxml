// Bookmarks whose `w:bookmarkStart` sits between blocks (a child of `w:body`, `w:tc` or
// `w:sdtContent`) rather than in a paragraph. Word reads each as starting at the next paragraph,
// so REF and PAGEREF fields and internal links find it there. The model lists them apart from
// paragraph `bookmarks` (`DocumentModel.blockBookmarks`): their markers are not rewritten on save.
import { getW, type XmlElement } from './xml';
import type { Block, DocumentModel, Paragraph } from './model';
import { documentParagraphs } from './cell-blocks';

/** Names of bookmarks whose `w:bookmarkStart` sits between blocks, by the paragraph each opens. */
const blockStarts = new WeakMap<Paragraph, string[]>();

/**
 * Reads the block-level `w:bookmarkStart` elements of a story or table cell in source order,
 * giving each to the next paragraph read, or to the last one when no paragraph follows.
 */
export function blockBookmarkReader(): {
	marker(element: XmlElement): void;
	block(block: Block): void;
	end(): void;
} {
	let pending: string[] = [];
	let last: Paragraph | undefined;
	const give = (paragraph: Paragraph | undefined) => {
		if (!paragraph || !pending.length) return;
		blockStarts.set(paragraph, [...(blockStarts.get(paragraph) ?? []), ...pending]);
		pending = [];
	};
	return {
		marker(element) {
			const name = getW(element, 'name');
			if (name) pending.push(name);
		},
		block(block) {
			const paragraphs = documentParagraphs([block]);
			give(paragraphs[0]);
			last = paragraphs.at(-1) ?? last;
		},
		end: () => give(last),
	};
}

/** The names of `model.blockBookmarks`, by the id of the paragraph each opens. */
export function blockBookmarksByParagraph(
	model: Pick<DocumentModel, 'blockBookmarks'>,
): Map<string, string[]> {
	const names = new Map<string, string[]>();
	for (const [name, id] of model.blockBookmarks ?? [])
		names.set(id, [...(names.get(id) ?? []), name]);
	return names;
}

/** `[name, paragraphId]` for each bookmark read by `blockBookmarkReader` in `blocks`, in order. */
export function blockBookmarkTargets(blocks: readonly Block[]): [string, string][] {
	return documentParagraphs(blocks).flatMap((paragraph) =>
		(blockStarts.get(paragraph) ?? []).map((name): [string, string] => [name, paragraph.id]),
	);
}
