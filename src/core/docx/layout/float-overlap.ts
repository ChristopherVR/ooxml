// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// `allowOverlap="0"` as Word 16 lays it out (measured from its PDF exports): when a drawing would
// overlap one placed before it on the page and either of the two disallows overlap, Word moves the
// later one right until it touches the earlier one's right edge (one twip still overlapping), or,
// when that would carry it past the column's right edge, down to the earlier one's bottom. Floating
// tables keep their own rule (flow-floating-table.ts).
import type { LayoutFloatBox } from './result';

/** One twip in CSS pixels: Word leaves the moved drawing overlapping by this much. */
const TWIP_PX = 1 / 15;

interface Placed {
	xPx: number;
	yPx: number;
	widthPx: number;
	heightPx: number;
}

/** Overlapping by more than the twip Word leaves after moving a drawing. */
const SLACK_PX = TWIP_PX * 1.5;
const overlaps = (a: Placed, b: Placed) =>
	a.xPx < b.xPx + b.widthPx - SLACK_PX &&
	b.xPx < a.xPx + a.widthPx - SLACK_PX &&
	a.yPx < b.yPx + b.heightPx - SLACK_PX &&
	b.yPx < a.yPx + a.heightPx - SLACK_PX;

/**
 * `position` moved clear of the boxes already placed on the page, as Word moves a drawing that may
 * not overlap (or may not be overlapped). `columnRightPx` is the right edge of the anchor's column.
 */
export function clearOfOverlaps<T extends Placed>(
	position: T,
	allowOverlap: false | undefined,
	placed: readonly LayoutFloatBox[],
	columnRightPx: number,
): T {
	const next = { ...position };
	for (let guard = 0; guard <= placed.length; guard++) {
		const blocker = placed.find(
			(box) =>
				!box.inCell &&
				(allowOverlap === false || box.allowOverlap === false) &&
				overlaps(next, box),
		);
		if (!blocker) return next;
		const right = blocker.xPx + blocker.widthPx - TWIP_PX;
		if (right + next.widthPx <= columnRightPx + TWIP_PX) next.xPx = right;
		else next.yPx = blocker.yPx + blocker.heightPx - TWIP_PX;
	}
	return next;
}
