// The pages of a right-to-left worksheet (Sheet Right-to-Left). A page is laid out as for any other
// sheet, from its first column, and each box is then turned over to its place on the paper: the
// first column, the print titles and the row headings lie at the right edge. The text, pictures and
// drawings inside the boxes are not turned over.
import type { PixelBox } from '../layout/anchors';
import type { PrintMergeSpan } from '../layout/print-merges';
import { mirroredBorders, planeBox } from '../layout/right-to-left';
import type { PrintAxis } from './paint-merged-borders';

const RIGHT_TO_LEFT = { rightToLeft: true };

/** Where the boxes of a page `width` wide (its headings included) lie in a right-to-left sheet. */
export function rightToLeftPage(width: number) {
	const box = (from: PixelBox): PixelBox => {
		const placed = planeBox(RIGHT_TO_LEFT, from);
		return { ...placed, x: width + placed.x };
	};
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
