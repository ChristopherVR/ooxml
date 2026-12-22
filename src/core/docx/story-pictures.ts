// The pictures of a story's blocks, those in its tables and in the text boxes that a save can
// write back included. Pictures inside a drawing group belong to the group and are not listed.
import { mapBlockParagraphsDeep } from './document-paragraphs';
import type { InlineImage } from './inline-model';
import type { Block } from './model';

/** Whether the paragraphs of a text box can be changed: a legacy VML box keeps its source. */
export const writableTextBox = (image: InlineImage): boolean =>
	Boolean(image.textBoxContent) &&
	!image.vmlFloat &&
	!image.vmlPicture &&
	!image.shape?.legacyVml &&
	!image.shape?.groupChildren;

/**
 * `blocks` with each picture replaced by what `map` returns for it; the same array when it returned
 * every picture unchanged. Pictures in deleted text are passed over.
 */
export function mapStoryPictures(
	blocks: Block[],
	map: (picture: InlineImage) => InlineImage,
): Block[] {
	let changed = false;
	const drawing = (image: InlineImage): InlineImage => {
		if (image.textBoxContent) {
			if (!writableTextBox(image)) return image;
			const inner = mapStoryPictures(image.textBoxContent.blocks, map);
			return inner === image.textBoxContent.blocks
				? image
				: { ...image, textBoxContent: { ...image.textBoxContent, blocks: inner } };
		}
		return image.partName && !image.shape ? map(image) : image;
	};
	const next = mapBlockParagraphsDeep(blocks, (paragraph) => {
		let edited = false;
		const runs = paragraph.runs.map((run) => {
			if (!run.image || run.revision?.kind === 'delete' || run.revision?.kind === 'moveFrom')
				return run;
			const image = drawing(run.image);
			if (image === run.image) return run;
			edited = true;
			return { ...run, image };
		});
		if (!edited) return paragraph;
		changed = true;
		return { ...paragraph, runs };
	});
	return changed ? next : blocks;
}

/** Every picture {@link mapStoryPictures} would pass to its callback, in document order. */
export function storyPictures(blocks: Block[]): InlineImage[] {
	const found = new Set<InlineImage>();
	mapStoryPictures(blocks, (picture) => {
		found.add(picture);
		return picture;
	});
	return [...found];
}
