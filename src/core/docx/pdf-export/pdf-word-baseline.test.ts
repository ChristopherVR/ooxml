import { describe, expect, it } from 'vitest';
import { wordBaselinePx, wordPdfPageBaselinePx } from './pdf-word-baseline';

describe("Word's baselines (wordBaselinePx)", () => {
	const rows = (px: number) => Math.round((px * 600) / 96);
	// Line top, height and ascent in 1/600 inch rows; the expected rows are those of Word 16 PDFs.
	const baseline = (top: number, height: number, ascent: number) =>
		rows(wordBaselinePx((top * 96) / 600, (height * 96) / 600, (ascent * 96) / 600));

	it("hangs a line whose height has a fraction under half a row from its top's row", () => {
		// Calibri 12 pt at a 1417 twip top margin: 122.07 rows a line, 95.21 rows of ascent.
		const top = 1417 / 2.4;
		expect([0, 1, 2, 3].map((line) => baseline(top + line * 122.0703, 122.0703, 95.2148))).toEqual([
			685, 807, 930, 1052,
		]);
	});

	it('stands a line whose height has a larger fraction on its bottom row', () => {
		// Calibri 11 pt: 111.90 rows a line, 24.62 rows of descent under the baseline.
		const top = 1417 / 2.4;
		expect([0, 1, 7, 8].map((line) => baseline(top + line * 111.8978, 111.8978, 87.2803))).toEqual([
			677, 789, 1461, 1572,
		]);
	});
});

describe("Word's PDF y for a device row (wordPdfPageBaselinePx)", () => {
	// The y Word 16 wrote for a baseline `row` 1/600 inch rows below the top of a page `heightPt`
	// tall, from the PDFs of line-pitch.docx (A4) and line-pitch-letter.docx (US Letter).
	const pdfY = (row: number, heightPt: number) =>
		heightPt - (wordPdfPageBaselinePx(row / 6.25, (heightPt * 4) / 3) * 3) / 4;

	it('writes A4 rows from the 841.92 pt box top, 0.025 pt lower every 1/4.8 of the box', () => {
		const a4 = 16838 / 20;
		expect(pdfY(580, a4)).toBeCloseTo(772.32, 3);
		expect(pdfY(5989, a4)).toBeCloseTo(123.14, 3);
	});

	it('writes US Letter rows from its own top, by the same steps', () => {
		expect(pdfY(476, 792)).toBeCloseTo(734.88, 3);
		expect(pdfY(3265, 792)).toBeCloseTo(400.15, 3);
		expect(pdfY(4224, 792)).toBeCloseTo(285.045, 3);
	});
});
