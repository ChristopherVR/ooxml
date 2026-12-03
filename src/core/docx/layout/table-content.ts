import type { LayoutLine, LayoutParagraphBox } from './result';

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
