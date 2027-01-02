// The text in the boxes of a drawing that only its markup describes: of a shape, and of every member
// of a group.
import { mapStoryBlocks } from './cell-blocks';
import type { InlineImage } from './inline-model';
import { mapMergeTextBoxes } from './mail-merge/text-boxes';
import type { Block } from './model';
import type { ShapeSpec } from './shape-model';

/** `image` with what `map` makes of the text of each box, in one order for every like drawing. */
export const mapDrawingStories = (
	image: InlineImage,
	map: (blocks: Block[]) => Block[],
): InlineImage =>
	mapMergeTextBoxes({ type: 'paragraph', id: '', runs: [{ text: '', image }] }, map).runs[0]!
		.image!;

/**
 * Whether Word takes `image` in the text only, and not in a footnote, an endnote or a text box: a
 * shape, a group, a canvas and ink. It opens no file with one there that has a text box in it, empty or
 * not, and does not save one with any other. Pictures, charts, SmartArt, locked canvases and VML
 * artwork may be there.
 */
export const isDrawingObject = (image: InlineImage): boolean =>
	!image.shape?.lockedCanvas &&
	(Boolean(image.ink || (image.shape && !image.shape.legacyVml)) || holdsTextBox(image));

/** Whether a drawing, or a member of it at any depth, has a text box (`w:txbxContent`), empty or not. */
const holdsTextBox = ({
	shape,
	textBoxContent,
	textBoxText,
	textBoxEditable,
}: Partial<InlineImage> & { shape?: ShapeSpec }): boolean =>
	Boolean(
		textBoxEditable ||
		textBoxText ||
		textBoxContent?.blocks.length ||
		shape?.text?.length ||
		shape?.groupChildren?.some(holdsTextBox),
	);

/** Whether a text box of `image` has such a drawing. */
export const nestsDrawingObjects = (image: InlineImage): boolean =>
	[image.textBoxContent?.blocks ?? [], ...drawingTexts(image)].some((blocks) => {
		let found = false;
		mapStoryBlocks(blocks, (paragraph) => {
			found ||= paragraph.runs.some((run) => run.image && isDrawingObject(run.image));
			return paragraph;
		});
		return found;
	});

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
