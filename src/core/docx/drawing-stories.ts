// The text in the boxes of a drawing that only its markup describes: of a shape, and of every member
// of a group.
import { mapStoryBlocks } from './cell-blocks';
import type { InlineImage } from './inline-model';
import { mapMergeTextBoxes } from './mail-merge/text-boxes';
import type { Block } from './model';

/** `image` with what `map` makes of the text of each box, in one order for every like drawing. */
export const mapDrawingStories = (
	image: InlineImage,
	map: (blocks: Block[]) => Block[],
): InlineImage =>
	mapMergeTextBoxes({ type: 'paragraph', id: '', runs: [{ text: '', image }] }, map).runs[0]!
		.image!;

/** The text in each box of `image`, in that order. */
export function drawingTexts(image: InlineImage): Block[][] {
	const found: Block[][] = [];
	mapDrawingStories(image, (blocks) => (found.push(blocks), blocks));
	return found;
}

/** `image` without the bookmarks in its boxes that `isGone` names. */
export function withoutBookmarks(
	image: InlineImage,
	isGone: (name: string) => boolean,
): InlineImage {
	const visit = (blocks: Block[]): Block[] =>
		mapStoryBlocks(blocks, (paragraph) => {
			const { bookmarks, bookmarkAnchors, ...rest } = mapMergeTextBoxes(paragraph, visit);
			if (!bookmarks && !bookmarkAnchors) return rest;
			const names = bookmarks?.filter((name) => !isGone(name));
			const anchors = bookmarkAnchors?.anchors.filter(({ name }) => !isGone(name));
			return {
				...rest,
				...(names?.length && { bookmarks: names }),
				...(anchors?.length && { bookmarkAnchors: { ...bookmarkAnchors!, anchors } }),
			};
		});
	return mapDrawingStories(image, visit);
}
