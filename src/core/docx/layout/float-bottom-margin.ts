// Wrapping drawings positioned from their paragraph near the page's bottom margin, as Word 16 lays
// them out in compatibility mode 15 (scripts/docx-word-anchor-bottom-probe.ps1, recorded in
// fixtures/anchored-box-bottom-margin):
// - a drawing that would pass the bottom margin moves up to end there, and its paragraph stays on
//   the page, when the raised drawing still starts below the paragraph (square and top-and-bottom
//   wrapping alike); otherwise the paragraph moves to the next page;
// - a later drawing of the same paragraph that may not overlap a raised one, and that moving down
//   would carry past the margin, stacks above it instead (float-overlap.ts);
// - a top-and-bottom drawing stacked that way above the paragraph's bottom moves the paragraph to
//   the next page; a square one stays, its text wrapping beside it.
// The page-fit decision (`anchorFloatsPassBottomMargin`, asked while the paragraph flows) and the
// final positions (position-floats.ts) run the same placement, so no drawing ends below the bottom
// margin on a page its anchor kept.
import { clearOfOverlaps, type OverlapBlocker } from './float-overlap';
import { drawingSizePage, sizeRelativeFloat } from './float-relative-size';
import {
	anchorPointForFloat,
	isParagraphAnchoredV,
	pageFrames,
	placeBodyFloat,
	type FloatPlacement,
} from './floats';
import type { LayoutFloat } from './input';
import type { LayoutColumnBox, LayoutLine, LayoutPageBox } from './result';
import { wrapsText } from './wrap';

/** Rounding slack for comparing positions. */
const EPSILON_PX = 1e-6;

/** Whether `float` is a body drawing that Word keeps above the bottom margin. */
export function keptAboveBottomMargin(float: LayoutFloat, keepAboveBottomMargin: boolean): boolean {
	return (
		keepAboveBottomMargin &&
		wrapsText(float) &&
		isParagraphAnchoredV(float) &&
		float.textBox?.autofit !== 'shape'
	);
}

/**
 * `position` moved up to end at `limitPx` when it would pass it and the raised drawing still starts
 * at or below the paragraph's bottom (`paragraphBottomPx`); otherwise unchanged.
 */
export function raiseToBottomMargin<T extends { yPx: number; heightPx: number }>(
	position: T,
	limitPx: number,
	paragraphBottomPx: number,
): T {
	const raised = limitPx - position.heightPx;
	if (
		position.yPx + position.heightPx > limitPx + EPSILON_PX &&
		raised >= paragraphBottomPx - EPSILON_PX
	)
		position.yPx = raised;
	return position;
}

/** A placed drawing with what clearing it of its siblings needs. */
interface Sibling {
	float: LayoutFloat;
	position: FloatPlacement;
}

/**
 * Where the drawings of one paragraph end up once raised to the bottom margin and cleared of each
 * other (the same steps position-floats.ts takes on the page), in the order given.
 */
function settleAnchorFloats(
	siblings: readonly Sibling[],
	limitPx: number,
	columnRightPx: number,
): { float: LayoutFloat; before: FloatPlacement; after: FloatPlacement }[] {
	const placed: (OverlapBlocker & { float: LayoutFloat })[] = [];
	return siblings.map(({ float, position }) => {
		const after = clearOfOverlaps(position, float.allowOverlap, placed, columnRightPx, limitPx);
		placed.push({
			float,
			xPx: after.xPx,
			yPx: after.yPx,
			widthPx: after.widthPx,
			heightPx: after.heightPx,
			...(float.allowOverlap === false ? { allowOverlap: false as const } : {}),
		});
		return { float, before: position, after };
	});
}

/**
 * Whether a paragraph's drawings kept above the bottom margin, placed together, push it to the next
 * page: one still ends below the margin, or a top-and-bottom one was stacked above the paragraph's
 * bottom to clear a sibling. Asked once each drawing alone fits (floatExceedsBottomLimit).
 */
export function anchorFloatsPassBottomMargin(
	page: LayoutPageBox,
	column: Pick<LayoutColumnBox, 'xPx' | 'widthPx'>,
	paragraph: { topPx: number; heightPx: number; spaceBeforePx?: number },
	lines: readonly LayoutLine[],
	floats: readonly LayoutFloat[],
	preWrapLines?: readonly LayoutLine[],
): boolean {
	const kept = floats.filter((float) => keptAboveBottomMargin(float, true));
	if (kept.length < 2) return false;
	const limitPx = page.heightPx - page.marginBottomPx;
	const paragraphBottomPx = paragraph.topPx + paragraph.heightPx;
	const sizePage = drawingSizePage(page, page.index + 1);
	const siblings = kept.map((authored) => {
		const float = sizeRelativeFloat(authored, sizePage);
		const frames = pageFrames(
			page,
			column,
			paragraph,
			anchorPointForFloat(float, lines, preWrapLines),
		);
		const position = raiseToBottomMargin(
			placeBodyFloat(float, frames, true),
			limitPx,
			paragraphBottomPx,
		);
		return { float, position };
	});
	const columnRightPx = page.marginLeftPx + column.xPx + column.widthPx;
	return settleAnchorFloats(siblings, limitPx, columnRightPx).some(
		({ float, before, after }) =>
			after.yPx + after.heightPx > limitPx + EPSILON_PX ||
			(float.wrap === 'topAndBottom' &&
				after.yPx < before.yPx - EPSILON_PX &&
				after.yPx < paragraphBottomPx - EPSILON_PX),
	);
}
