/**
 * Blocks the browser makes by itself in a list editor.
 *
 * Enter and most drops copy the block they split or move, token and all. A paragraph dragged to
 * the end of another one comes with a new block without a token, which stands for no paragraph:
 * the editor could not be read, so paragraph formats stopped being drawn and a shared edit was
 * cancelled. Such a block takes the format of the paragraph before it, as Enter there would.
 *
 * @module render/inline-list-adopt
 */
import type { InlineListSession } from './inline-list-types';

export function adoptInlineListBlocks(session: InlineListSession, root: HTMLElement): void {
	const blocks = Array.from(root.children) as HTMLElement[];
	const isKnown = (block: HTMLElement): boolean =>
		Boolean(block.dataset.pptxListParagraph) || session.paragraphNodes.has(block);
	for (const [index, block] of blocks.entries()) {
		if (isKnown(block) || !['DIV', 'P'].includes(block.tagName)) {
			continue;
		}
		const neighbour =
			blocks.slice(0, index).reverse().find(isKnown) ?? blocks.slice(index + 1).find(isKnown);
		const token = neighbour?.dataset.pptxListParagraph;
		if (token) {
			block.dataset.pptxListParagraph = token;
		}
	}
}
