/**
 * Word's PDF grid: Word 16's "Save as PDF" writes font sizes, the page box and baselines in whole
 * 1/600 inch (0.12 pt) units, measured from its own PDFs (issue #382). DOM-free.
 */
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';

/** Temporarily inverts the page's top-down CSS-pixel transform for point-based paths. */
export function inWordPdfPagePoints(
	page: PdfVectorPage,
	layoutHeightPx: number,
	paint: () => void,
) {
	page.save();
	page.op(`${4 / 3} 0 0 ${-4 / 3} 0 ${layoutHeightPx} cm`);
	try {
		paint();
	} finally {
		page.restore();
	}
}

/** `pt` rounded to the nearest 1/600 inch, ties up: 11 pt is drawn at 11.04, 10.5 at 10.56. */
export function wordPdfPt(pt: number): number {
	// The epsilon keeps exact ties (10.5 pt is 87.5 units) from rounding down after a product.
	return (Math.floor((pt * 600) / 72 + 0.5 + 1e-9) * 72) / 600;
}

/** A border's width, truncated to the PDF grid in CSS pixels. */
export function wordPdfBorderPx(px: number): number {
	return Math.floor((px * 600) / 96 + 1e-9) * (96 / 600);
}

/** A CSS pixel length (96 per inch) rounded to the nearest 1/600 inch, ties up. */
export function wordPdfPx(px: number): number {
	return (wordPdfPt((px * 72) / 96) * 96) / 72;
}

/** The five significant digits Word writes for a text run's horizontal origin in points. */
export function wordPdfTextOriginPx(px: number): number {
	return Number((px * 0.75).toPrecision(5)) / 0.75;
}

/** Word rounds font advances through 1/64 of a PDF width unit or device row. */
export function roundWordPdfAdvance(advance: number): number {
	return Math.round(Math.round(advance * 64) / 64);
}
