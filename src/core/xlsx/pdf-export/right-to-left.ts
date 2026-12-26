// The pages of a right-to-left worksheet (Sheet Right-to-Left). A page is laid out as for any other
// sheet, from its first column, and each box is then turned over to its place on the paper: the
// first column, the print titles and the row headings lie at the right edge. The text, pictures and
// drawings inside the boxes are not turned over.
import type { PixelBox } from '../layout/anchors';
import type { PrintMergeSpan } from '../layout/print-merges';
import type { BordersView, CellView } from '../layout/types';
import type { PrintAxis } from './paint-merged-borders';

/** Left and right swapped, as the side a text overflows to decides which columns it reaches. */
export function mirroredText<T extends Pick<CellView, 'hAlign'>>(view: T): T {
	if (view.hAlign !== 'left' && view.hAlign !== 'right') return view;
	return { ...view, hAlign: view.hAlign === 'left' ? 'right' : 'left' };
}

/** A cell's `left` border is on its leading edge (`start` in ISO 29500 Strict), here the right. */
function mirroredBorders({ left, right, ...edges }: BordersView): BordersView {
	return { ...edges, ...(right && { left: right }), ...(left && { right: left }) };
}

/** Where the boxes of a page `width` wide (its headings included) lie in a right-to-left sheet. */
export function rightToLeftPage(width: number) {
	const box = (from: PixelBox): PixelBox => ({ ...from, x: width - from.x - from.w });
	return {
		box,
		borders: mirroredBorders,
		/** The limits of an overflowing text, given and returned as left and right edges. */
		span: ({ left, right }: { left: number; right: number }) => ({
			left: width - right,
			right: width - left,
		}),
		/** The arguments of `paintMergedBorders`: the last column of the merge is its left one. */
		merge: (merge: PrintMergeSpan, { indices, positions, start }: PrintAxis) => {
			const { range, colspan } = merge;
			return {
				merge: {
					...merge,
					range: {
						start: { row: range.start.row, col: range.end.col },
						end: { row: range.end.row, col: range.start.col },
					},
				},
				columns: {
					indices: indices.slice(start, start + colspan).reverse(),
					positions: positions
						.slice(start, start + colspan + 1)
						.reverse()
						.map((x) => width - x),
					start: 0,
				},
			};
		},
	};
}
