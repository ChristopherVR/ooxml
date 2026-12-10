import { documentRevisionBlockLists, mapBlockParagraphs } from '../document-paragraphs';
import type { Block, DocumentModel, InlineImage, Paragraph } from '../model';
import type { CompareContext } from './context';
import { isAtomicRun } from './tokens';

const textOf = (paragraph: Paragraph) =>
	paragraph.runs
		.filter((run) => !run.image)
		.map((run) => run.text)
		.join('');

function appearance(image: InlineImage): unknown {
	const {
		drawingId: _id,
		drawingName: _name,
		textBoxText: _text,
		textBoxContent,
		shape,
		...other
	} = image;
	const shapeAppearance = shape && { ...shape, text: [] };
	return {
		...other,
		shape: shapeAppearance,
		textBoxContent: textBoxContent && { ...textBoxContent, blocks: [] },
	};
}

function candidates(blocks: Block[], context: CompareContext): Map<string, InlineImage[]> {
	const boxes = new Map<string, InlineImage[]>();
	for (const block of blocks) {
		if (block.type !== 'paragraph' || context.whole.has(block.id)) continue;
		for (const run of block.runs) {
			const image = run.image;
			const content = image?.textBoxContent;
			if (
				!image ||
				!content?.blocks.length ||
				content.wordArt ||
				image.vmlFloat ||
				image.partName ||
				image.shape?.groupChildren ||
				content.blocks.some(
					(inner) =>
						inner.type !== 'paragraph' ||
						inner.contentControl ||
						inner.runs.some((part) => isAtomicRun(part) || part.commentIds?.length),
				)
			)
				continue;
			const key = JSON.stringify([textOf(block), appearance(image)]);
			const found = boxes.get(key);
			if (found) found.push(image);
			else boxes.set(key, [image]);
		}
	}
	return boxes;
}

function withBoxes(blocks: Block[], boxes: Map<InlineImage, InlineImage>): Block[] {
	if (!boxes.size) return blocks;
	return blocks.map((block) => {
		if (block.type !== 'paragraph' || !block.runs.some((run) => run.image && boxes.has(run.image)))
			return block;
		return {
			...block,
			runs: block.runs.map((run) =>
				run.image && boxes.has(run.image) ? { ...run, image: boxes.get(run.image)! } : run,
			),
		};
	});
}

/** Compare unique unlinked text boxes in situ, then use the revised drawing in the outer story. */
export function compareStoryTextBoxes(
	original: Block[],
	revised: Block[],
	context: CompareContext,
	compareInner: (original: Block[], revised: Block[], context: CompareContext) => Block[],
): { original: Block[]; revised: Block[] } {
	if (!context.compareTextBoxes) return { original, revised };
	const aBoxes = candidates(original, context);
	const bBoxes = candidates(revised, context);
	if (!aBoxes.size || !bBoxes.size) return { original, revised };
	const before = new Map<InlineImage, InlineImage>();
	const after = new Map<InlineImage, InlineImage>();
	for (const [key, left] of aBoxes) {
		const right = bBoxes.get(key);
		const a = left[0];
		const b = right?.[0];
		if (left.length !== 1 || right?.length !== 1 || !a?.textBoxContent || !b?.textBoxContent)
			continue;
		const inner = compareInner(a.textBoxContent.blocks, b.textBoxContent.blocks, context);
		const image = { ...b, textBoxContent: { ...b.textBoxContent, blocks: inner } };
		before.set(a, image);
		after.set(b, image);
	}
	context.textBoxesMatched += after.size;
	return {
		original: withBoxes(original, before),
		revised: withBoxes(revised, after),
	};
}

/**
 * The text boxes (and groups) of a document; with `kind`, only those a comparison shows
 * deleted or inserted whole (moves included).
 */
export function countTextBoxes(model: DocumentModel, kind?: 'delete' | 'insert'): number {
	const kinds = kind && [kind, kind === 'delete' ? 'moveFrom' : 'moveTo'];
	let count = 0;
	for (const blocks of documentRevisionBlockLists(model))
		mapBlockParagraphs(blocks, (paragraph) => {
			for (const run of paragraph.runs) {
				const image = run.image;
				if (kinds && !kinds.includes(run.revision?.kind ?? '')) continue;
				if (image?.textBoxContent || image?.textBoxText || image?.shape?.groupChildren) count++;
			}
			return paragraph;
		});
	return count;
}
