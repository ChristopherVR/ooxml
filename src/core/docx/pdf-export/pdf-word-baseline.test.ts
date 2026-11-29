import { describe, expect, it } from 'vitest';
import { wordBaselinePx, wordPdfLineXPx, wordPdfPageBaselinePx } from './pdf-word-baseline';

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

/**
 * Positions Word 16 wrote with Microsoft Print to PDF as its printer, one in the middle of each
 * 0.024 pt step (0 to 4 steps): [page, width and height in twips, [column, x] pairs, [row, y]
 * pairs], counted in 1/600 inch from the box's left and top edges. Word writes 2 decimals from
 * 100 pt up.
 */
const WORD: [string, number, number, [number, number][], [number, number][]][] = [
	[
		'A4',
		11906,
		16838,
		[
			[321, 38.52],
			[1018, 122.18],
			[2066, 247.97],
			[3043, 365.23],
		],
		[
			[423, 791.16],
			[1438, 669.34],
			[2925, 490.87],
			[4407, 313.01],
			[5889, 135.14],
		],
	],
	[
		'Letter',
		12240,
		15840,
		[
			[328, 39.36],
			[1047, 125.66],
			[2125, 255.05],
			[2976, 357.19],
		],
		[
			[406, 743.28],
			[1351, 629.86],
			[2745, 462.55],
			[4139, 295.25],
			[5539, 127.22],
		],
	],
	[
		'A3',
		16838,
		23811,
		[
			[423, 50.76],
			[1438, 172.58],
			[2921, 350.57],
			[4306, 516.79],
		],
		[
			[569, 1122.24],
			[2033, 946.54],
			[4133, 694.51],
			[6233, 442.49],
			[8327, 191.18],
		],
	],
	[
		'A5',
		8391,
		11906,
		[
			[248, 29.76],
			[716, 85.944],
			[1456, 174.77],
			[2147, 257.71],
		],
		[
			[324, 556.44],
			[1018, 473.14],
			[2068, 347.11],
			[3118, 221.09],
			[4168, 95.064],
		],
	],
	[
		'Legal',
		12240,
		20160,
		[],
		[
			[493, 948.84],
			[1724, 801.1],
			[3503, 587.59],
			[5282, 374.09],
			[7061, 160.58],
		],
	],
	[
		'22 inch',
		31680,
		31680,
		[],
		[
			[732, 1496.16],
			[2704, 1259.5],
			[5498, 924.19],
			[8286, 589.61],
			[11080, 254.3],
		],
	],
];

describe("Word's PDF positions for device rows and columns (#382)", () => {
	// The page is drawn from its own height (twips / 20 pt); Word's y is counted from the box top.
	const pdfY = (row: number, heightPt: number) =>
		heightPt - (wordPdfPageBaselinePx(row / 6.25, (heightPt * 4) / 3) * 3) / 4;
	const pdfX = (column: number, widthPt: number) =>
		(wordPdfLineXPx({}, {}, column / 6.25, (widthPt * 4) / 3) * 3) / 4;

	it.each(WORD)(
		'writes %s rows where Word does, one 0.024 pt step at a time',
		(_, _w, h, _x, ys) => {
			for (const [row, y] of ys) expect(Math.abs(pdfY(row, h / 20) - y)).toBeLessThan(0.0051);
		},
	);

	it.each(WORD.filter((page) => page[3].length))(
		'writes %s line starts where Word does',
		(_, w, _h, xs) => {
			for (const [column, x] of xs) expect(Math.abs(pdfX(column, w / 20) - x)).toBeLessThan(0.0051);
		},
	);

	it('steps where Word does, not every (rows - 1) / 4.8 rows of the box', () => {
		const near = (value: number, word: number) =>
			expect(Math.abs(value - word)).toBeLessThan(0.0051);
		const a4 = 16838 / 20;
		near(pdfY(709, a4), 756.82);
		near(pdfY(5130, a4), 226.25);
		near(pdfY(6600, a4), 49.824);
		near(pdfY(680, 792), 710.38);
		near(pdfY(6198, 792), 48.144);
	});

	it('writes the rows of line-pitch.docx and line-pitch-letter.docx as Word did', () => {
		const a4 = 16838 / 20;
		const near = (value: number, word: number) =>
			expect(Math.abs(value - word)).toBeLessThan(0.0051);
		near(pdfY(580, a4), 772.32);
		near(pdfY(5989, a4), 123.14);
		near(pdfY(476, 792), 734.88);
		near(pdfY(3265, 792), 400.15);
		near(pdfY(4224, 792), 285.05);
	});

	it("starts an A4 line at a 1417 twip margin at Word's 70.824 pt, not 70.85", () => {
		expect(pdfX(1417 / 2.4, 11906 / 20)).toBeCloseTo(70.824, 3);
		expect(pdfX(600, 12240 / 20)).toBeCloseTo(72.024, 3);
	});

	it('moves the rest of a line with its first fragment', () => {
		const line = {};
		const widthPx = (11906 / 20) * (4 / 3);
		const start = wordPdfLineXPx(line, {}, 94.4667, widthPx);
		expect(wordPdfLineXPx(line, {}, 200.25, widthPx) - 200.25).toBeCloseTo(start - 94.4667, 9);
	});
});
