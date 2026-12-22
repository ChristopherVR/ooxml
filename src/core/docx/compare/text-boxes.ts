import { documentRevisionBlockLists, mapBlockParagraphs } from '../document-paragraphs';
import type { Block, DocumentModel, InlineImage, Paragraph } from '../model';
import type { CompareContext } from './context';
import { insertionOf } from './combine/revisions';
import { isAtomicRun } from './tokens';

/** The warning given when a text box compared in place also changed position. */
export const MOVED_BOX_WARNING =
	'A text box that changed position was compared in place; its new position is kept without a tracked change.';

const textOf = (paragraph: Paragraph) =>
	paragraph.runs
		// A combination pairs boxes by the text both copies started from.
		.filter((run) => !run.image && !insertionOf(run))
		.map((run) => run.text)
		.join('');

/** Where a floating box sits; an edit elsewhere (a margin, the text above) often changes it. */
function position(image: InlineImage): unknown {
	const placement = image.placement;
	return (
		placement && [
			placement.align,
			placement.offsetXPx,
			placement.relativeFrom,
			placement.alignV,
			placement.offsetYPx,
			placement.relativeFromV,
			placement.offsetXPercent,
			placement.offsetYPercent,
		]
	);
}

/** Everything that pairs two boxes: their look, without their text or their position. */
function appearance(image: InlineImage): unknown {
	const {
		drawingId: _id,
		drawingName: _name,
		textBoxText: _text,
		textBoxContent,
		shape,
		placement,
		...other
	} = image;
	const shapeAppearance = shape && { ...shape, text: [] };
	const placementAppearance = placement && {
		...placement,
		align: undefined,
		offsetXPx: undefined,
		relativeFrom: undefined,
		alignV: undefined,
		offsetYPx: undefined,
		relativeFromV: undefined,
		offsetXPercent: undefined,
		offsetYPercent: undefined,
	};
	return {
		...other,
		placement: placementAppearance,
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
				// A legacy VML text box is also a source-backed float; its story compares in place.
				(image.vmlFloat && !image.shape?.legacyVml) ||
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
		// OOXML has no tracked change for a drawing's position: the revised one is kept, with a warning.
		if (JSON.stringify(position(a)) !== JSON.stringify(position(b)))
			context.warn(MOVED_BOX_WARNING);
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
