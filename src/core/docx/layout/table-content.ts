import { sameTextFrame } from './flow-text-frame';
import type { LayoutParagraph } from './input';
import type { LayoutLine, LayoutParagraphBox } from './result';

/**
 * Whether `paragraph` enters or leaves a Word text frame after `previous` (or moves to another
 * one). Word adds the space after and the space before across that boundary even inside a table
 * cell, where it lays the framed paragraphs in the cell's flow and ignores the frame's position.
 */
export function crossesTextFrame(
	previous: LayoutParagraph | undefined,
	paragraph: LayoutParagraph,
): boolean {
	if (!previous || (!previous.textFrame && !paragraph.textFrame)) return false;
	return !sameTextFrame(previous.textFrame, paragraph.textFrame);
}

/** Extra space before a paragraph after the previous paragraph's space has been reserved. */
export function cellSpacingBefore(
	beforePx: number,
	previousAfterPx: number,
	addParagraphSpacing: boolean,
): number {
	return addParagraphSpacing ? beforePx : Math.max(0, beforePx - previousAfterPx);
}

/** A cell's final line keeps its paragraph spacing when testing a row split. */
export function cellLineBottom(
	box: LayoutParagraphBox,
	line: LayoutLine,
	trailingPx: number,
): number {
	return (
		box.yPx +
		line.yPx +
		line.heightPx +
		(box.tableFragmentBottomPx ?? box.tableFrameInsets?.bottom ?? 0) +
		(line === box.lines.at(-1) ? trailingPx : 0)
	);
}
/** Parallel cell stories need the greatest bottom, independent of source ordering. */
export function cellContentBottom(boxes: readonly LayoutParagraphBox[], paddingBottom = 0): number {
	return Math.max(
		0,
		...boxes.map(
			(box) => box.yPx + box.heightPx + (box.tableFrameInsets?.bottom ?? 0) + paddingBottom,
		),
	);
}
