/**
 * Where Word 16's Save as PDF puts a baseline: its line rule on the 1/600 inch device grid and
 * the way it writes device rows as PDF y (issue #382). Loaded with the PDF export's text extras
 * (`pdf-text-extras`), not with the eager entry. DOM-free.
 */
import { wordPdfPx, wordPdfTextOriginPx } from './pdf-units';
import type { LayoutFragment, LayoutLine } from '../layout/index';

/** 1/600 inch device rows per CSS pixel. */
const ROWS_PER_PX = 600 / 96;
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
	if (after > 1e-6) {
		const afterRows = row(after);
		rows =
			afterRows === 0 && height + after - Math.floor(height + after) >= 0.5
				? row(top + height + after) - row(descent)
				: row(top) + Math.max(row(ascent), row(height + after) - afterRows - row(descent));
	} else {
		rows =
			height - Math.floor(height) < 0.5
				? row(top) + Math.floor((Math.floor(height) + ascent - descent) / 2 + 0.5 - 1e-9)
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

/** Word floors a legacy centered cell's text origin to twips before snapping to the printer. */
export function wordPdfLegacyCellColumnRows(xPx: number, overhangsColumn: boolean): number {
	const twips = Math.floor(xPx * 15 + 1e-9);
	// Each twip is 5/12 of a printer column. An overhanging table rounds ties down.
	return Math.floor((twips * 5 + (overhangsColumn ? 5 : 6)) / 12);
}

/** A horizontal drawing position on Word's PDF page grid. */
export function wordPdfPageColumnPx(xPx: number, pageWidthPx: number): number {
	return wordPdfAxisPx(wordPdfColumnRows(xPx), wordPdfPx(pageWidthPx));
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

/**
 * `baselinePx`, a baseline on the 1/600 inch rows of a page `pageHeightPx` tall (counted from the
 * page's top, which the export draws from its own height: 841.9 pt for A4), moved to where Word's
 * PDF writes that row: from the top of the page box (whole rows: 841.92 pt for A4), through
 * `wordPdfAxisPx`.
 */
export function wordPdfPageBaselinePx(baselinePx: number, pageHeightPx: number): number {
	if (!(pageHeightPx > 0)) return baselinePx;
	const boxPx = wordPdfPx(pageHeightPx);
	return wordPdfAxisPx(row(baselinePx * ROWS_PER_PX), boxPx) - (boxPx - pageHeightPx);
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
	const shift = baselinePx - (lineTop + line.baselinePx);
	const extra = line.extraBelowPx ?? 0;
	const ruled = wordBaselinePx(
		lineTop,
		line.heightPx - extra,
		line.baselinePx,
		(line.spaceAfterPx ?? 0) + extra,
	);
	return wordPdfPageBaselinePx(
		Math.abs(shift) < 1e-6 ? ruled : wordPdfPx(ruled + shift),
		pageHeightPx,
	);
}

let lastLine: object | undefined;
let lastShiftPx = 0;
let lastTabLine: object | undefined;
let lastTabs: LayoutFragment[] = [];

/** Absolute positional tabs round their stop and the aligned span separately. */
export function wordPdfPositionalTextXPx(
	line: Pick<LayoutLine, 'rightToLeft'> & Partial<Pick<LayoutLine, 'fragments'>>,
	paragraphXPx: number,
	offsetPx: number,
	pageWidthPx: number,
): number | undefined {
	if (!(pageWidthPx > 0)) return undefined;
	if (line !== lastTabLine) {
		lastTabLine = line;
		lastTabs = line.fragments?.filter((fragment) => fragment.tab) ?? [];
	}
	for (let index = lastTabs.length - 1; index >= 0; index--) {
		const tab = lastTabs[index]!;
		if (tab.xPx + tab.widthPx > offsetPx + 1e-6) continue;
		if (!tab.positionalTab) return undefined;
		const { alignment, followingPx } = tab.positionalTab;
		const divisor = alignment === 'center' ? 2 : 1;
		const start = tab.xPx + tab.widthPx;
		const stop = row((start + followingPx / divisor) * ROWS_PER_PX);
		const shift = Math.floor(row(followingPx * ROWS_PER_PX) / divisor);
		const columns = wordPdfColumnRows(paragraphXPx) + stop - shift + (line.rightToLeft ? 1 : 0);
		return wordPdfTextOriginPx(wordPdfAxisPx(columns, wordPdfPx(pageWidthPx))) + offsetPx - start;
	}
	return undefined;
}

/**
 * `xPx` on `line` moved with the line's start, which Word writes at its whole column's place on
 * a page `pageWidthPx` wide (`wordPdfAxisPx`): an A4 line at a 1417 twip margin starts at
 * 70.824 pt. For left-aligned text, Word rounds the column origin and the left indent
 * separately before writing the start with five significant digits. The remaining fragments
 * keep their positions relative to the first one. Tab leaders retain the page's own grid (#432).
 */
export function wordPdfLineXPx(
	line: Pick<LayoutLine, 'horizontalAlignment' | 'rightToLeft'> &
		Partial<Pick<LayoutLine, 'fragments'>>,
	fragment: { leader?: unknown; xPx?: number },
	xPx: number,
	pageWidthPx: number,
	columnRows?: number,
): number {
	if (fragment.leader) return xPx;
	if (fragment.xPx !== undefined) {
		const tabX = wordPdfPositionalTextXPx(line, xPx - fragment.xPx, fragment.xPx, pageWidthPx);
		if (tabX !== undefined) return tabX;
	}
	if (line !== lastLine && pageWidthPx > 0) {
		lastLine = line;
		const lineOffset = fragment.xPx ?? 0;
		const columnX = xPx - lineOffset;
		const rows =
			line.horizontalAlignment && fragment.xPx !== undefined
				? wordPdfAlignedColumnRows(line.horizontalAlignment, columnX, line.rightToLeft)
				: line.rightToLeft
					? wordPdfColumnRows(xPx) + 1
					: (columnRows ?? wordPdfColumnRows(columnX)) + wordPdfColumnRows(lineOffset);
		lastShiftPx = wordPdfTextOriginPx(wordPdfAxisPx(rows, wordPdfPx(pageWidthPx))) - xPx;
	}
	return line === lastLine ? xPx + lastShiftPx : xPx;
}
