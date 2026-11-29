/**
 * Where Word 16's Save as PDF puts a baseline: its line rule on the 1/600 inch device grid and
 * the way it writes device rows as PDF y (issue #382). Loaded with the PDF export's text extras
 * (`pdf-text-extras`), not with the eager entry. DOM-free.
 */
import { wordPdfPx } from './pdf-units';

/** 1/600 inch device rows per CSS pixel. */
const ROWS_PER_PX = 600 / 96;
const row = (value: number) => Math.floor(value + 0.5 + 1e-9);

/**
 * Word's baseline, in CSS pixels, for a single-spaced line whose top is `topPx` from the page's
 * top, `heightPx` tall, with its baseline `ascentPx` below its top. Measured from Word 16's Save
 * as PDF (issue #382): lines keep the exact layout pitch, and the baseline is a whole number of
 * 1/600 inch rows below the line's top rounded to a row when the line's height in rows has a
 * fraction under one half, else a whole number of rows above its rounded bottom. The ascent rows
 * (the larger of `floor(ascent + 0.29)` and the height's whole rows less `floor(descent + 0.45)`)
 * and the descent rows (`descent` rounded) are fitted to Word's PDFs at 6.5 to 30 pt; checked on
 * single-spaced text, other spacing uses the same rule.
 */
export function wordBaselinePx(topPx: number, heightPx: number, ascentPx: number): number {
	const top = topPx * ROWS_PER_PX;
	const height = heightPx * ROWS_PER_PX;
	const ascent = ascentPx * ROWS_PER_PX;
	const descent = height - ascent;
	const rows =
		height - Math.floor(height) < 0.5
			? row(top) +
				Math.max(Math.floor(ascent + 0.29), Math.floor(height) - Math.floor(descent + 0.45))
			: row(top + height) - row(descent);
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

let lastLine: object | undefined;
let lastShiftPx = 0;

/**
 * `xPx` on `line` moved with the line's start, which Word writes at its whole column's place on
 * a page `pageWidthPx` wide (`wordPdfAxisPx`): an A4 line at a 1417 twip margin starts at
 * 70.824 pt, not 70.85. The first fragment drawn sets the line's move; the rest keep their places
 * relative to it. Tab leaders keep theirs: their dots are on the page's own grid (#432).
 */
export function wordPdfLineXPx(
	line: object,
	fragment: { leader?: unknown },
	xPx: number,
	pageWidthPx: number,
): number {
	if (fragment.leader) return xPx;
	if (line !== lastLine && pageWidthPx > 0) {
		lastLine = line;
		lastShiftPx = wordPdfAxisPx(row(xPx * ROWS_PER_PX), wordPdfPx(pageWidthPx)) - xPx;
	}
	return line === lastLine ? xPx + lastShiftPx : xPx;
}
