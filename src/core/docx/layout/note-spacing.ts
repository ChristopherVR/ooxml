import type { LayoutBlock, LayoutParagraph } from './input';
import { suppressesSpacing } from './keep-rules';
import { NO_TWIPS } from './units';
import { twips } from '../index';

/**
 * A note's blocks with the space that shows on the page. Word lays the notes out as one story,
 * whatever pages and columns they fall on: the space above a note is the larger of its space before
 * and the space after the note before it (their sum with doNotUseHTMLParagraphAutoSpacing),
 * contextual spacing compares it with its neighbours, and automatic space before is not used at the
 * top of the first note (Word 16.0.20625, 96 documents in modes 14 and 15).
 */
export function noteStorySpacing(
	blocks: LayoutBlock[],
	previous: LayoutBlock | undefined,
	next: LayoutBlock | undefined,
	addParagraphSpacing: boolean,
): LayoutBlock[] {
	return blocks.map((block, index) => {
		if (block.kind !== 'paragraph') return block;
		const above = paragraphOf(blocks[index - 1] ?? previous);
		const below = paragraphOf(blocks[index + 1] ?? next);
		const before = block.spacingBeforeTwips ?? NO_TWIPS;
		const after = block.spacingAfterTwips ?? NO_TWIPS;
		let shownBefore = before;
		if (!index && !previous && block.spacingBeforeAuto) shownBefore = NO_TWIPS;
		else if (above && suppressesSpacing(block, above)) shownBefore = NO_TWIPS;
		// Inside a note the stack takes off the space after that shows; contextual spacing hides it.
		else if (above && !addParagraphSpacing && (!index || suppressesSpacing(above, block)))
			shownBefore = twips(Math.max(0, before - (above.spacingAfterTwips ?? 0)));
		const shownAfter = below && suppressesSpacing(block, below) ? NO_TWIPS : after;
		return shownBefore === before && shownAfter === after
			? block
			: { ...block, spacingBeforeTwips: shownBefore, spacingAfterTwips: shownAfter };
	});
}

const paragraphOf = (block: LayoutBlock | undefined): LayoutParagraph | undefined =>
	block?.kind === 'paragraph' ? block : undefined;
