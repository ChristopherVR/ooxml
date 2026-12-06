// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// `allowOverlap="0"` as Word 16 lays it out (measured from its PDF exports): when a drawing would
// overlap one placed before it on the page and either of the two disallows overlap, Word moves the
// later one right until it touches the earlier one's right edge (one twip still overlapping), or,
// when that would carry it past the column's right edge, down to the earlier one's bottom. Floating
// tables keep their own rule (flow-floating-table.ts). Also here: where a column-relative drawing
// is measured from when floats narrow its anchor line.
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

/**
 * Where a paragraph's line starts when floats that text wraps around narrow it from the left.
 * Word 16 measures a drawing anchored in that paragraph with `relativeFrom="column"` from there
 * (keeping the column's width): measured with a square-wrapped picture beside the anchor line, an
 * offset of 50 pt landed 50 pt right of the picture's wrap distance, not of the column.
 */
export function wrappedLineStartPx(
	placed: readonly LayoutFloatBox[],
	column: { startPx: number; widthPx: number },
	line: { topPx: number; bottomPx: number },
): number {
	let start = column.startPx;
	for (const box of placed) {
		if (box.wrap === undefined || box.wrap === 'none' || box.wrap === 'topAndBottom') continue;
		if (box.inCell || box.yPx >= line.bottomPx || box.yPx + box.heightPx <= line.topPx) continue;
		// Only a float on the left of the column pushes the text start.
		if (box.xPx + box.widthPx / 2 >= column.startPx + column.widthPx / 2) continue;
		start = Math.max(start, box.xPx + box.widthPx + (box.wrapSidesPx?.right ?? 0));
	}
	return start;
}
