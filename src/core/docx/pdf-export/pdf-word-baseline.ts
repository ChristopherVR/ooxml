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
 * `baselinePx`, a baseline on the 1/600 inch rows of a page `pageHeightPx` tall (counted from the
 * page's top, which the export draws from its own height: 841.9 pt for A4), moved to where Word's
 * PDF writes that row. Word writes row `r` at the top of the page box (whole rows: 841.92 pt for
 * A4) less `0.12 r` pt and less one more 0.025 pt step for each `(rows - 1) / 4.8` rows down the
 * box, `rows` being the box's height in rows (#382): 0 to 0.1 pt lower than the plain grid down
 * an A4 page, measured on Word 16's PDFs of A4, US Letter and 22 inch pages.
 */
export function wordPdfPageBaselinePx(baselinePx: number, pageHeightPx: number): number {
	if (!(pageHeightPx > 0)) return baselinePx;
	const boxPx = wordPdfPx(pageHeightPx);
	const steps = Math.round((row(baselinePx * ROWS_PER_PX) * 4.8) / (row(boxPx * ROWS_PER_PX) - 1));
	return baselinePx + (steps * 0.1) / 3 - (boxPx - pageHeightPx);
}
