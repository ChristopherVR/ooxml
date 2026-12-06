import type { LayoutTableFloating } from './input';
import { FLOATING_TABLE_MIN_SIDE_WIDTH_PX, type Exclusion } from './wrap';

/** Where a nested floating table sits in its cell when the cell's text runs beside it. */
export interface NestedFloatPlacement {
	/** Left edge of the table in the cell's content box. */
	xPx: number;
	/** `paragraph`: below the text before it, as its anchor paragraph; `cell`: from the cell top. */
	from: 'paragraph' | 'cell';
	offsetYPx: number;
}

/**
 * Word 16 lays a floating table nested in a cell out like one on the page, with the cell standing
 * in for the page and its margins (measured, `table-word-layout` n01-n08): horizontally it is
 * placed in the cell's content box (aligned or offset from its left edge, whatever its anchor);
 * vertically a text anchor is the paragraph after it, and a margin or page anchor is the top of
 * the cell, where an alignment keeps it at the top. The cell's text runs beside it on both sides
 * when there is room for it, which is when this returns a placement.
 */
export function nestedFloatPlacement(
	floating: LayoutTableFloating | undefined,
	cellWidthPx: number,
	tableWidthPx: number,
): NestedFloatPlacement | undefined {
	if (!floating) return undefined;
	const { distance } = floating;
	const footprint = tableWidthPx + distance.leftPx + distance.rightPx;
	if (cellWidthPx - footprint < FLOATING_TABLE_MIN_SIDE_WIDTH_PX) return undefined;
	const room = Math.max(0, cellWidthPx - tableWidthPx);
	const xPx =
		floating.alignH === 'right' || floating.alignH === 'outside'
			? room
			: floating.alignH === 'center'
				? room / 2
				: floating.alignH
					? 0
					: Math.max(0, Math.min(floating.offsetXPx, room));
	return floating.relativeFromV === 'paragraph'
		? { xPx, from: 'paragraph', offsetYPx: floating.offsetYPx }
		: { xPx, from: 'cell', offsetYPx: floating.alignV ? 0 : floating.offsetYPx };
}

/** The area of the cell a nested floating table keeps from the text. */
export function nestedFloatExclusion(
	floating: LayoutTableFloating,
	xPx: number,
	yPx: number,
	widthPx: number,
	heightPx: number,
	tableId: string,
): Exclusion {
	const { distance } = floating;
	return {
		xPx: xPx - distance.leftPx,
		yPx: yPx - distance.topPx,
		widthPx: widthPx + distance.leftPx + distance.rightPx,
		heightPx: heightPx + distance.topPx + distance.bottomPx,
		topAndBottom: false,
		bothSides: true,
		minSideWidthPx: FLOATING_TABLE_MIN_SIDE_WIDTH_PX,
		fromTable: true,
		tableId,
	};
}
