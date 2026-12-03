/**
 * Where Word 16's Save as PDF puts a baseline: its line rule on the 1/600 inch device grid and
 * the way it writes device rows as PDF y (issue #382). Loaded with the PDF export's text extras
 * (`pdf-text-extras`), not with the eager entry. DOM-free.
 */
import { wordPdfCoordinatePt, wordPdfPx } from './pdf-units';
import type { LayoutFragment, LayoutLine } from '../layout/result';

/** 1/600 inch device rows per CSS pixel. */
const ROWS_PER_PX = 600 / 96;
/** Hundredths of a millimetre per CSS pixel, used by Word's printer geometry. */
const HIMETRIC_PER_PX = 2540 / 96;
const row = (value: number) => Math.floor(value + 0.5 + 1e-9);

/**
 * Word's baseline, in CSS pixels, for a single-spaced line whose top is `topPx` from the page's
 * top, `heightPx` tall, with its baseline `ascentPx` below its top and `spaceAfterPx` below it on
 * the paragraph's final line. Measured from Word 16's Save as PDF (issue #382): lines keep the
 * exact layout pitch; without space after, when the line's height in 1/600 inch rows has a
 * fraction under one half, the baseline sits `row((floor(H) + A - D) / 2)` rows below `row(top)`
 * (centring the `A + D` text box inside the `floor(H)`-row line box), else `row(D)` rows above
 * `row(top + H)`. On a paragraph's last line with space after `S > 0`, when `S` rounds to a
 * non-zero row count `sRows` (or `H + S` has a fraction under one half), the baseline is
 * `row(top) + max(row(A), row(H + S) - sRows - row(D))`; only when `sRows === 0` and
 * `frac(H + S) >= 0.5` does it stand `row(D)` rows above `row(top + H + S)`.
 */
export function wordBaselinePx(
	topPx: number,
	heightPx: number,
	ascentPx: number,
	spaceAfterPx = 0,
): number {
	const top = topPx * ROWS_PER_PX;
	const height = heightPx * ROWS_PER_PX;
	const ascent = ascentPx * ROWS_PER_PX;
	const descent = height - ascent;
	const after = spaceAfterPx * ROWS_PER_PX;
	let rows: number;
	// Authored line tops on a half-row use the same physical conversion as text columns.
	const topRow = isTwipHalfStep(topPx, top) ? physicalDevicePosition(topPx) : row(top);
	if (after > 1e-6) {
		const afterRows = row(after);
		rows =
			afterRows === 0 && height + after - Math.floor(height + after) >= 0.5
				? row(top + height + after) - row(descent)
				: topRow + Math.max(row(ascent), row(height + after) - afterRows - row(descent));
	} else {
		rows =
			height - Math.floor(height) < 0.5
				? topRow + Math.floor((Math.floor(height) + ascent - descent) / 2 + 0.5 - 1e-9)
				: row(top + height) - row(descent);
	}
	return rows / ROWS_PER_PX;
}

/**
 * How much shorter than its page box, in 1/600 inch rows, Word's PDF writer takes each axis of the
 * page when it turns device rows into PDF units: 0.9455 rows (4 HIMETRIC, 0.04 mm), fitted on Word
 * 16 PDFs made with Microsoft Print to PDF as its printer (A4, A3, A5, B5, US Letter and Legal and
 * 22 inch pages: 30,825 of 30,840 positions; #382). The amount comes from the printer Word lays the
 * page out for: another printer moves it (the PDFs attached to #382 need about 1.04 across and
 * 1.06 down), and a page size the printer does not have moves it by up to 0.2 rows.
 */
const SHORT_ROWS = 0.9455;

/**
 * Where Word's PDF puts device row (or column) `rows` of a page axis `boxPx` long, in CSS pixels
 * from the box's top (or left) edge. Word writes positions in 1/3000 inch units (0.024 pt, five a
 * row) and scales the rows so that the axis less `SHORT_ROWS` fills the box: `floor(5 r N /
 * (N - SHORT_ROWS) + 0.531)` units for `N` box rows. So positions fall one unit lower (or further
 * right) about every fifth of the page, the "0.025 pt steps" once listed as unexplained (#382).
 */
function wordPdfAxisPx(rows: number, boxPx: number): number {
	const box = row(boxPx * ROWS_PER_PX);
	return Math.floor((5 * rows * box) / (box - SHORT_ROWS) + 0.531) * 0.032;
}

/** A horizontal device position. Word resolves a half-column tie on a 1/16 pt layout grid. */
export function wordPdfColumnRows(xPx: number): number {
	const position = xPx * ROWS_PER_PX;
	if (Math.abs(position - Math.floor(position) - 0.5) < 1e-9) {
		const sixteenthsOfPoint = Math.round(xPx * 12);
		return row((sixteenthsOfPoint * ROWS_PER_PX) / 12);
	}
	return row(position);
}

/** Advances a PDF text origin in printer columns, then projects the new position onto the page. */
export function advanceWordPdfColumnPx(
	originXPx: number,
	advance: number,
	pageWidthPx: number,
): number {
	const box = row(pageWidthPx * ROWS_PER_PX);
	if (box <= 1) return originXPx + advance / ROWS_PER_PX;
	const column = row((originXPx * ROWS_PER_PX * (box - SHORT_ROWS)) / box);
	return wordPdfAxisPx(column + advance, pageWidthPx);
}

/** Word aligns the rounded width within the rounded bounds on the 600 dpi grid. */
export function wordPdfAlignedColumnRows(
	alignment: NonNullable<LayoutLine['horizontalAlignment']>,
	originXPx: number,
	rightToLeft = false,
	textWidthPx = alignment.textWidthPx,
): number {
	const left = wordPdfColumnRows(originXPx + alignment.leftPx);
	const width = alignment.roundCellWidth
		? row((alignment.rightPx - alignment.leftPx) * ROWS_PER_PX)
		: wordPdfColumnRows(originXPx + alignment.rightPx) - left;
	const extra = Math.max(0, width - row(textWidthPx * ROWS_PER_PX));
	const shift =
		alignment.kind === 'right' ? extra : rightToLeft ? Math.ceil(extra / 2) : Math.floor(extra / 2);
	return left + shift + (rightToLeft ? 1 : 0);
}

/** Word writes text-matrix origins to 0.001 pt below 100 pt and 0.01 pt above it. */
function wordPdfCoordinatePx(px: number): number {
	return wordPdfCoordinatePt(px * 0.75) / 0.75;
}

/** Word writes the rounded device height of a font through the page's vertical PDF scale. */
export function wordPdfFontSizePx(sizePx: number, pageHeightPx: number): number {
	if (!(pageHeightPx > 0)) return wordPdfPx(sizePx);
	return wordPdfCoordinatePx(wordPdfAxisPx(row(sizePx * ROWS_PER_PX), wordPdfPx(pageHeightPx)));
}

/**
 * `baselinePx`, a baseline on the 1/600 inch rows of a page `pageHeightPx` tall (counted from the
 * page's top, which the export draws from its own height: 841.9 pt for A4), moved to where Word's
 * PDF writes that row: from the top of the page box (whole rows: 841.92 pt for A4), through
 * `wordPdfAxisPx`.
 */
export function wordPdfPageBaselinePx(baselinePx: number, pageHeightPx: number): number {
	if (!(pageHeightPx > 0)) return baselinePx;
	return pageHeightPx - wordPdfCoordinatePt(wordPdfPageRowPt(baselinePx, pageHeightPx)) / 0.75;
}

/** The unrounded absolute PDF point coordinate of a printer row. */
export function wordPdfPageRowPt(yPx: number, pageHeightPx: number): number {
	const boxPx = wordPdfPx(pageHeightPx);
	return (boxPx - wordPdfAxisPx(row(yPx * ROWS_PER_PX), boxPx)) * 0.75;
}

/** A vertical rule's device column, measured from the left edge of the PDF page. */
export function wordPdfPageColumnPx(xPx: number, pageWidthPx: number): number {
	return wordPdfAxisPx(row(xPx * ROWS_PER_PX), wordPdfPx(pageWidthPx));
}

/** Word truncates explicit page-relative frame origins with a tenth-column allowance. */
export function wordFrameTextOriginPx(xPx: number): number {
	return Math.floor(xPx * ROWS_PER_PX + 0.1) / ROWS_PER_PX;
}

function isTwipHalfStep(px: number, steps: number): boolean {
	const twips = px * 15;
	return (
		Math.abs(twips - Math.round(twips)) < 1e-8 && Math.abs(steps - Math.floor(steps) - 0.5) < 1e-8
	);
}

/** Snap a source position to the printer grid, including physical half-row and half-column ties. */
export function wordPdfBoxOriginPx(px: number): number {
	const steps = px * ROWS_PER_PX;
	return (isTwipHalfStep(px, steps) ? physicalDevicePosition(px) : row(steps)) / ROWS_PER_PX;
}

function physicalDevicePosition(px: number): number {
	const steps = px * ROWS_PER_PX;
	const physical = row((row(px * HIMETRIC_PER_PX) / HIMETRIC_PER_PX) * ROWS_PER_PX);
	// A twip position can fall below a nominal half-step boundary at single precision.
	if (isTwipHalfStep(px, steps))
		return Math.min(physical, Math.round(Math.fround(px) * ROWS_PER_PX));
	return physical;
}

function textOriginColumn(xPx: number): number {
	const steps = xPx * ROWS_PER_PX;
	// Word resolves a horizontal half-column tie on a 1/16-point text layout grid.
	return isTwipHalfStep(xPx, steps)
		? row((Math.round(xPx * 12) * ROWS_PER_PX) / 12)
		: physicalDevicePosition(xPx);
}
const indentColumns = (widthPx: number) => Math.floor(widthPx * ROWS_PER_PX + 0.5 - 1e-9);

type LinePosition = Partial<
	Pick<
		LayoutLine,
		'fragments' | 'centerAlignEdgesPx' | 'rightAlignEdgePx' | 'rightToLeft' | 'textIndentPx'
	>
>;

/** Word aligns the nominal line width in whole columns before positioning its text matrices. */
export function wordTextRunStartColumn(
	line: LinePosition,
	paragraphXPx: number,
	offsetPx: number,
	roundSpanUp = false,
): number {
	const first = line.fragments?.[0];
	const last = line.fragments?.at(-1);
	// Word draws RTL paragraphs one printer column beyond the computed alignment edge.
	const rtlShift = Number(!!line.rightToLeft);
	if (first && last) {
		const center = line.centerAlignEdgesPx;
		const right = center?.right ?? line.rightAlignEdgePx;
		if (right !== undefined) {
			const span = (last.xPx + last.widthPx - first.xPx) * ROWS_PER_PX;
			const width = roundSpanUp ? Math.ceil(span - 1e-9) : row(span);
			const rightEdge = row((paragraphXPx + right) * ROWS_PER_PX);
			const freeLeft = rightEdge - width;
			const half = line.rightToLeft ? Math.ceil : Math.floor;
			const lineStart = center
				? half((freeLeft + row((paragraphXPx + center.left) * ROWS_PER_PX)) / 2)
				: freeLeft;
			return lineStart + indentColumns(offsetPx - first.xPx) + rtlShift;
		}
	}
	let afterTab: LayoutFragment | undefined;
	for (let index = (line.fragments?.length ?? 0) - 1; index >= 0; index--) {
		const fragment = line.fragments?.[index];
		if (fragment?.tab && fragment.xPx + fragment.widthPx <= offsetPx + 1e-6) {
			afterTab = fragment;
			break;
		}
	}
	if (afterTab?.positionalTab) {
		const { alignment, followingPx } = afterTab.positionalTab;
		const textStart = afterTab.xPx + afterTab.widthPx;
		const divisor = alignment === 'center' ? 2 : 1;
		const stop = row((textStart + followingPx / divisor) * ROWS_PER_PX);
		const shift = Math.floor(row(followingPx * ROWS_PER_PX) / divisor);
		return (
			physicalDevicePosition(paragraphXPx) +
			stop -
			shift +
			indentColumns(offsetPx - textStart) +
			rtlShift
		);
	}
	if (line.textIndentPx !== undefined || afterTab)
		return physicalDevicePosition(paragraphXPx) + indentColumns(offsetPx) + rtlShift;
	return physicalDevicePosition(paragraphXPx + offsetPx) + rtlShift;
}

/** Convert a device column to the coordinate Word writes in a PDF text matrix. */
export function wordPdfTextRunColumnPx(column: number, pageWidthPx: number): number {
	return wordPdfCoordinatePx(wordPdfAxisPx(column, wordPdfPx(pageWidthPx)));
}

/**
 * The baseline on Word's page grid for a fragment on `line`: Word's line rule (`wordBaselinePx`)
 * shifted by any raise or lowering and written through `wordPdfPageBaselinePx`, else rounded to
 * a whole 1/600 inch row.
 */
export function wordFragmentBaselinePx(
	baselinePx: number,
	line: { heightPx: number; baselinePx?: number; extraBelowPx?: number; spaceAfterPx?: number },
	lineTop: number,
	contentControlTag: unknown,
	pageHeightPx: number,
): number {
	if (line.baselinePx === undefined || contentControlTag) return wordPdfPx(baselinePx);
	return wordPdfPageBaselinePx(
		wordFragmentDeviceBaselinePx(baselinePx, line, lineTop),
		pageHeightPx,
	);
}

/** A fragment's baseline on the printer grid, before mapping the row to PDF points. */
export function wordFragmentDeviceBaselinePx(
	baselinePx: number,
	line: { heightPx: number; baselinePx?: number; extraBelowPx?: number; spaceAfterPx?: number },
	lineTop: number,
): number {
	if (line.baselinePx === undefined) return wordPdfPx(baselinePx);
	const shift = baselinePx - (lineTop + line.baselinePx);
	const extra = line.extraBelowPx ?? 0;
	const ruled = wordBaselinePx(
		lineTop,
		line.heightPx - extra,
		line.baselinePx,
		(line.spaceAfterPx ?? 0) + extra,
	);
	return Math.abs(shift) < 1e-6 ? ruled : wordPdfPx(ruled + shift);
}

let lastLine: object | undefined;
let lastShiftPx = 0;

/**
 * `xPx` on `line` moved with the line's start, which Word writes at its whole column's place on
 * a page `pageWidthPx` wide (`wordPdfAxisPx`): an A4 line at a 1417 twip margin starts at
 * 70.824 pt, not 70.85. Word writes the start with five significant digits. The first fragment
 * sets the line's move; the rest keep their places relative to it. Tab leaders retain the
 * page's own grid (#432).
 */
export function wordPdfLineXPx(
	line: LinePosition,
	fragment: { leader?: unknown; xPx?: number },
	xPx: number,
	pageWidthPx: number,
): number {
	if (fragment.leader) return xPx;
	if (line !== lastLine && pageWidthPx > 0) {
		lastLine = line;
		const fromRight =
			line.rightAlignEdgePx !== undefined && fragment.xPx !== undefined
				? line.rightAlignEdgePx - fragment.xPx
				: 0;
		const right = (xPx + fromRight) * ROWS_PER_PX;
		// At an exact device edge, round the width from the right. This also sends a
		// half-column span outwards, where rounding the start itself would shorten it.
		const exactRight = fromRight > 0 && Math.abs(right - row(right)) < 1e-8;
		// Center the complete painted span. Keep the layout origin for tabs and highlights,
		// whose positions are calculated separately from these text matrices.
		const centered =
			line.centerAlignEdgesPx &&
			line.fragments?.[0] &&
			!line.fragments[0].tab &&
			!line.fragments.some((part) => part.background);
		const leftIndented =
			line.textIndentPx !== undefined &&
			line.centerAlignEdgesPx === undefined &&
			line.rightAlignEdgePx === undefined;
		const column =
			line.rightToLeft || centered || leftIndented
				? wordTextRunStartColumn(
						line,
						xPx - (fragment.xPx ?? 0),
						fragment.xPx ?? 0,
						!!centered && !line.rightToLeft && !line.centerAlignEdgesPx?.wrappedTail,
					)
				: exactRight
					? row(right) - row(fromRight * ROWS_PER_PX)
					: textOriginColumn(xPx);
		const drawn = wordPdfAxisPx(column, wordPdfPx(pageWidthPx));
		lastShiftPx = wordPdfCoordinatePx(drawn) - xPx;
	}
	return line === lastLine ? xPx + lastShiftPx : xPx;
}
