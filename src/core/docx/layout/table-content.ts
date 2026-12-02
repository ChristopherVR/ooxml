import type { LayoutParagraphBox } from './result';

/** Extra space before a paragraph after the previous paragraph's space has been reserved. */
export function cellSpacingBefore(
	beforePx: number,
	previousAfterPx: number,
	addParagraphSpacing: boolean,
): number {
	return addParagraphSpacing ? beforePx : Math.max(0, beforePx - previousAfterPx);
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
