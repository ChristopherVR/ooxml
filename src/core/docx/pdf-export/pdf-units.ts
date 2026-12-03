/**
 * Word's PDF grid: Word 16's "Save as PDF" writes font sizes, the page box and baselines in whole
 * 1/600 inch (0.12 pt) units, measured from its own PDFs (issue #382). DOM-free.
 */
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';

/** Paint in absolute PDF points without losing the page offset to matrix rounding. */
export function inWordPdfPagePoints(
	page: PdfVectorPage,
	pageHeightPx: number,
	paint: () => void,
): void {
	page.save();
	// Combining these transforms loses coordinate precision in single-precision PDF readers.
	page.op('1.333333333333333 0 0 -1.333333333333333 0 0 cm');
	page.concat([1, 0, 0, 1, 0, -pageHeightPx * 0.75]);
	paint();
	page.restore();
}

/** `pt` rounded to the nearest 1/600 inch, ties up: 11 pt is drawn at 11.04, 10.5 at 10.56. */
export function wordPdfPt(pt: number): number {
	// The epsilon keeps exact ties (10.5 pt is 87.5 units) from rounding down after a product.
	return (Math.floor((pt * 600) / 72 + 0.5 + 1e-9) * 72) / 600;
}

/** A CSS pixel value rounded down to the Word PDF grid. */
export function floorWordPdfPx(px: number): number {
	return Math.floor((px * 600) / 96 + 1e-9) * (96 / 600);
}

/** A CSS pixel length (96 per inch) rounded to the nearest 1/600 inch, ties up. */
export function wordPdfPx(px: number): number {
	return (wordPdfPt((px * 72) / 96) * 96) / 72;
}

/** Word writes drawing and text coordinates to 0.001 pt below 100 pt and 0.01 pt above it. */
export function wordPdfCoordinatePt(pt: number): number {
	return Number(pt.toFixed(Math.abs(pt) < 100 ? 3 : 2));
}

/** Round through 1/64 of the target unit before snapping to a whole unit. */
export function roundWordPdfAdvance(advance: number): number {
	return Math.round(Math.round(advance * 64) / 64);
}

/** Word formats a text coordinate before writing the PDF text matrix. */
export function wordPdfTextOriginPx(px: number): number {
	return wordPdfCoordinatePt(px * 0.75) / 0.75;
}

/** A border's width, truncated to the PDF grid in CSS pixels. */
export function wordPdfBorderPx(px: number): number {
	return Math.floor((px * 600) / 96 + 1e-9) * (96 / 600);
}
