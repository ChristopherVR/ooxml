import type { LayoutCellBorders, LayoutParagraphBorders } from './input';
import type { LayoutParagraphFrame } from './result';

/**
 * Word reserves a border's width above and below a bordered paragraph whose top and bottom lines
 * cast a shadow: the box sits that far under the previous paragraph, and the shadow strip under
 * it takes the same room before the next one.
 */
export function paragraphShadowInsets(borders: LayoutParagraphBorders | undefined) {
	return {
		topPx: borders?.top?.shadow ? borders.top.widthPx : 0,
		bottomPx: borders?.bottom?.shadow ? borders.bottom.widthPx : 0,
	};
}

/** A filled rectangle, relative to the top-left corner of a paragraph frame. */
export interface ParagraphShadowRect {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
	color: string;
}

/**
 * The shadow of a paragraph frame `heightPx` tall: the box moved right and down by the width of
 * its right and bottom lines (the right strip starts one line below a top line that has a shadow), drawn outside the box, as Word draws `w:shadow` on those lines.
 */
export function paragraphShadowRects(
	frame: Pick<LayoutParagraphFrame, 'widthPx' | 'borders' | 'shadowTopPx'>,
	heightPx: number,
): ParagraphShadowRect[] {
	return borderShadowRects(frame.borders, frame.widthPx, heightPx, Boolean(frame.shadowTopPx));
}

/** Outside strips for a page, paragraph group or table cell, in local box coordinates. */
export function borderShadowRects(
	borders: LayoutCellBorders | undefined,
	widthPx: number,
	heightPx: number,
	offsetTop = Boolean(borders?.top?.shadow),
): ParagraphShadowRect[] {
	const { right, bottom } = borders ?? {};
	const rects: ParagraphShadowRect[] = [];
	const startPx = offsetTop ? (right?.widthPx ?? 0) : 0;
	if (right?.shadow && heightPx > startPx)
		rects.push({
			xPx: widthPx,
			yPx: startPx,
			widthPx: right.widthPx,
			heightPx: heightPx - startPx,
			color: right.color,
		});
	const endPx = widthPx + (right?.shadow ? right.widthPx : 0);
	if (bottom?.shadow && endPx > bottom.widthPx)
		rects.push({
			xPx: bottom.widthPx,
			yPx: heightPx,
			widthPx: endPx - bottom.widthPx,
			heightPx: bottom.widthPx,
			color: bottom.color,
		});
	return rects;
}
