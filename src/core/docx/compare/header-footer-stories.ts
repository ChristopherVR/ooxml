import { cellSourceBlocks } from '../cell-blocks';
import type { Block, HeaderFooterContent, HeaderFooterSlots, Paragraph, TextRun } from '../model';
import type { CompareContext } from './context';
import { isAtomicRun } from './tokens';

/** A story of plain text: no drawings, fields, links, lists, bookmarks or content controls. */
export function plainStory(content: HeaderFooterContent): boolean {
	return content.blocks.every(
		(block) =>
			block.type === 'paragraph' &&
			(!block.style || block.style === 'Header' || block.style === 'Footer') &&
			!block.numbering &&
			!block.bookmarks?.length &&
			!block.contentControl &&
			block.runs.every(
				(run) =>
					!isAtomicRun(run) && !run.style && !run.link && !run.field && !run.commentIds?.length,
			),
	);
}

export function rememberStory(
	slots: HeaderFooterSlots,
	slot: keyof HeaderFooterSlots,
	story: HeaderFooterContent | undefined,
): void {
	if (!story) return;
	switch (slot) {
		case 'default':
			slots.default = story;
			break;
		case 'first':
			slots.first = story;
			break;
		case 'even':
			slots.even = story;
			break;
	}
}

const isParagraph = (block: Block): block is Paragraph => block.type === 'paragraph';

/** Every run of a story, nested tables included. */
function storyRuns(blocks: readonly Block[], runs: TextRun[] = []): TextRun[] {
	for (const block of blocks)
		if (block.type === 'paragraph') runs.push(...block.runs);
		else
			for (const row of block.rows) for (const cell of row) storyRuns(cellSourceBlocks(cell), runs);
	return runs;
}

/**
 * Whether an original story can be shown deleted in the result: plain, or with every drawing
 * carried over as the original wrote it (its pictures, charts and objects copied).
 */
export function carriableStory(content: HeaderFooterContent, context: CompareContext): boolean {
	return (
		plainStory(content) ||
		storyRuns(content.blocks).every(
			(run) => !run.image || !!context.sourceImage(run.image) || !!run.image.sourceXml,
		)
	);
}

/**
 * Whether a revised story can be shown inserted in a new part: plain, or without drawings (its
 * links are written from their targets).
 */
export function insertableStory(content: HeaderFooterContent): boolean {
	return plainStory(content) || storyRuns(content.blocks).every((run) => !run.image);
}

/** An original story's blocks with each drawing replaced by the original's XML; undefined if one cannot be. */
export function carriedBlocks(
	blocks: readonly Block[],
	context: CompareContext,
): Block[] | undefined {
	let carried = true;
	const mapBlocks = (list: readonly Block[]): Block[] =>
		list.map((block): Block => {
			if (block.type === 'paragraph')
				return {
					...block,
					runs: block.runs.map((run) => {
						if (!run.image || run.image.sourceXml) return run;
						const image = context.sourceImage(run.image);
						if (!image) carried = false;
						return image ? { ...run, image } : run;
					}),
				};
			return {
				...block,
				rows: block.rows.map((row) =>
					row.map((cell) => {
						if (!cell.sourceBlocks) {
							return { ...cell, paragraphs: mapBlocks(cell.paragraphs).filter(isParagraph) };
						}
						const sourceBlocks = mapBlocks(cell.sourceBlocks);
						return {
							...cell,
							sourceBlocks,
							paragraphs: sourceBlocks.filter(isParagraph),
						};
					}),
				),
			};
		});
	const result = mapBlocks(blocks);
	return carried ? result : undefined;
}
