import { describe, expect, it } from 'vitest';
import {
	wordBaselinePx,
	wordFrameTextOriginPx,
	wordPdfFontSizePx,
	wordPdfLineXPx,
	wordPdfPageBaselinePx,
	wordPdfPageColumnPx,
	wordPdfTextRunColumnPx,
	wordTextRunStartColumn,
} from './pdf-word-baseline';
import type { LayoutLine } from '../layout/result';

it.each([
	[80, 612, 80.064],
	[80, 841.92, 80.04],
	[42, 300, 42.024],
	[160, 480, 160.01],
])('writes Word’s %d pt device font on a %d pt tall PDF page', (size, pageHeight, expected) => {
	expect(wordPdfFontSizePx(size / 0.75, pageHeight / 0.75) * 0.75).toBeCloseTo(expected, 6);
});

it.each([
	[1758, 732],
	[3258, 1357],
	[1530, 638],
	[3630, 1513],
])('places a %d twip text origin on the Word device column', (twips, column) => {
	const x = twips / 15;
	const line: LayoutLine = { yPx: 0, heightPx: 14, fragments: [], sourceStart: 0, sourceEnd: 0 };
	expect(wordTextRunStartColumn(line, x, 0)).toBe(column);
	expect(wordPdfLineXPx(line, {}, x, 816)).toBeCloseTo(wordPdfTextRunColumnPx(column, 816), 8);
});

it('measures a text run after a tab from its paragraph column', () => {
	// In tdf133605, Word places Heading level 2 at 107.42 pt after the numbering tab.
	const tabEndPx = 709 / 15;
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		sourceStart: 0,
		sourceEnd: 20,
		fragments: [
			{ text: '1.', xPx: 0, widthPx: 11.35, runIndex: 0 },
			{ text: '', xPx: 11.35, widthPx: tabEndPx - 11.35, runIndex: 0, tab: true },
			{ text: 'Heading level 2', xPx: tabEndPx, widthPx: 94, runIndex: 1 },
		],
	};
	const column = wordTextRunStartColumn(line, 96, tabEndPx);
	expect(wordPdfTextRunColumnPx(column, 816) * 0.75).toBeCloseTo(107.42, 2);
});

it.each([
	[1417, -426, 49.44],
	[1417, 709, 106.22],
	[1418, -428, 49.56],
	[1418, 707, 106.34],
	[1440, 709, 107.42],
])('places a %d twip left origin and %d twip indent on Word’s columns', (margin, indent, xPt) => {
	const xPx = indent / 15;
	const fragment = { text: 'Case: explicit first line', xPx, widthPx: 100, runIndex: 0 };
	const line = { fragments: [fragment], textIndentPx: xPx };
	const justified = { ...line, justifyAlign: true };
	for (const paragraphLine of [line, justified])
		expect(
			wordPdfLineXPx(paragraphLine, fragment, margin / 15 + xPx, 595.32 / 0.75) * 0.75,
		).toBeCloseTo(xPt, 6);
});

it('uses Word’s first device column for right-aligned bidirectional text', () => {
	// Native Word places the same Calibri text at 503.86 pt for explicit right alignment
	// and 503.98 pt for the RTL paragraph in the grouped text box of tdf69648.
	const origin = 256.702737 / 0.75;
	const right = 576.15 / 0.75 - origin;
	const width = 72.391602 / 0.75;
	const fragment = { text: 'Text in right box', xPx: right - width, widthPx: width, runIndex: 0 };
	const line = { rightAlignEdgePx: right, fragments: [fragment] };
	const rtl = { ...line, rightToLeft: true } as const;
	expect(wordPdfLineXPx(line, fragment, origin + fragment.xPx, 816) * 0.75).toBeCloseTo(503.86, 6);
	expect(wordPdfLineXPx(rtl, fragment, origin + fragment.xPx, 816) * 0.75).toBeCloseTo(503.98, 6);
	expect(wordTextRunStartColumn(rtl, origin, fragment.xPx)).toBe(4199);
});

it('rounds a centered positional tab and the following text width separately', () => {
	const followingPx = 90.4296875;
	const textStartPx = (11906 - 1417 - 1558) / 30 - followingPx / 2;
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		sourceStart: 0,
		sourceEnd: 15,
		fragments: [
			{
				text: '',
				xPx: followingPx,
				widthPx: textStartPx - followingPx,
				runIndex: 1,
				tab: true,
				positionalTab: { alignment: 'center', followingPx },
			},
		],
	};
	const column = wordTextRunStartColumn(line, 1417 / 15, textStartPx);
	// The second header placeholder in tdf164905 starts at 260.33 pt in Word.
	expect(wordPdfTextRunColumnPx(column, 595.32 / 0.75) * 0.75).toBeCloseTo(260.33, 6);
});

it('centers a PDF text line using the device columns its full span occupies', () => {
	// The first and last words in the centered DejaVu Sans heading in tdf136613.
	const origin = 44.96;
	const first = {
		text: 'Rotary',
		xPx: 106.01822916666669,
		widthPx: 100.13020833333334,
		runIndex: 0,
	};
	const last = { text: 'Clare', xPx: 330.7057291666667, widthPx: 77.94270833333333, runIndex: 0 };
	const line = {
		centerAlignEdgesPx: { left: 0, right: 514.6666666666667 },
		fragments: [first, last],
	};
	const pageWidth = 841.92 / 0.75;
	expect(wordPdfLineXPx(line, first, origin + first.xPx, pageWidth) * 0.75).toBeCloseTo(113.18, 6);
});

it('rounds the centered tail of a wrapped paragraph to the nearest span', () => {
	// The final word in a centered, multi-line table cell in tdf75573_lostTable.
	const origin = 50.64 / 0.75;
	const widthPx = 27.5 / 0.75;
	const right = 53.2 / 0.75;
	const fragment = { text: 'break', xPx: (right - widthPx) / 2, widthPx, runIndex: 0 };
	const line = {
		centerAlignEdgesPx: { left: 0, right, wrappedTail: true as const },
		fragments: [fragment],
	};
	expect(wordPdfLineXPx(line, fragment, origin + fragment.xPx, 595.32 / 0.75) * 0.75).toBeCloseTo(
		63.504,
		6,
	);
});

it.each([
	[4562, 228.05],
	[4567, 228.41],
	[4569, 228.41],
	[4570, 228.53],
])('places a frame at the native Word text column for a %d twip page offset', (twips, xPt) => {
	const frameX = wordFrameTextOriginPx(twips / 15);
	expect(wordPdfLineXPx({}, {}, frameX, 816) * 0.75).toBeCloseTo(xPt, 2);
});

it('places a vertical table rule on the column used by the native PDF', () => {
	// tdf78727: left edge of the 0.48 pt right-hand border of the floating table.
	expect(wordPdfPageColumnPx(89.81 / 0.75, 595.32 / 0.75) * 0.75).toBeCloseTo(89.784, 6);
});

describe("Word's baselines (wordBaselinePx)", () => {
	const rows = (px: number) => Math.round((px * 600) / 96);
	// Line top, height, ascent and optional space after in 1/600 inch rows; expected rows are Word 16's.
	const baseline = (top: number, height: number, ascent: number, after = 0) =>
		rows(
			wordBaselinePx(
				(top * 96) / 600,
				(height * 96) / 600,
				(ascent * 96) / 600,
				(after * 96) / 600,
			),
		);

	it("hangs a line whose height has a fraction under half a row from its top's row", () => {
		// Calibri 12 pt at a 1417 twip top margin: 122.07 rows a line, 95.21 rows of ascent.
		const top = 1417 / 2.4;
		expect([0, 1, 2, 3].map((line) => baseline(top + line * 122.0703, 122.0703, 95.2148))).toEqual([
			685, 807, 930, 1052,
		]);
	});

	it('converts a half-row top margin to the physical printer row before adding ascent', () => {
		// The native Times New Roman 14 pt probes vary the top margin by one twip.
		const height = 134.1552734375;
		const ascent = 108.91927083333334;
		expect([1133, 1134, 1135].map((twips) => baseline(twips / 2.4, height, ascent))).toEqual([
			581, 581, 582,
		]);
		expect(baseline(1134 / 2.4 + height, height, ascent)).toBe(716);
	});

	it('stands a line whose height has a larger fraction on its bottom row', () => {
		// Calibri 11 pt: 111.90 rows a line, 24.62 rows of descent under the baseline.
		const top = 1417 / 2.4;
		expect([0, 1, 7, 8].map((line) => baseline(top + line * 111.8978, 111.8978, 87.2803))).toEqual([
			677, 789, 1461, 1572,
		]);
	});

	it('centres the text box inside floor(H) rows when frac(H) < 0.5 (including 36–42.5 pt sizes)', () => {
		// font-sizes.docx lines 56 (Calibri 36 pt), 198 (Times 42.5 pt) and 322 (Arial 40 pt):
		// frac(A) > frac(D) with frac(A) + frac(D) >= 1 gives the extra row to ascent.
		expect(baseline(1658.532, 366.211, 285.645) - 1659).toBe(286);
		expect(baseline(2554.833, 407.257, 330.648) - 2555).toBe(331);
		expect(baseline(5137.322, 383.301, 312.663) - 5137).toBe(313);
	});

	it('places the last line of a paragraph with space after on Word 16 rows', () => {
		// glyph-positions.docx lines 27, 31, 35, 49 (space after 120–160 twips = 50–66.67 rows):
		// without space after these stood one row higher than Word 16.
		expect(baseline(4251.639, 95.825, 77.799, 50)).toBe(4330);
		expect(baseline(4763.687, 105.408, 85.579, 50)).toBe(4850);
		expect(baseline(1499.523, 95.825, 78.166, 50)).toBe(1578);
		// Isolated 1-twip space after (sRows = 0): when frac(H + S) >= 0.5 it still depends on top's
		// fraction (Times New Roman 11 pt, H = 105.408, S = 0.417 -> frac(H + S) = 0.825).
		expect(baseline(590.0, 105.408, 85.579, 1 / 2.4)).toBe(676);
		expect(baseline(591.25, 105.408, 85.579, 1 / 2.4)).toBe(677);
		// With sRows >= 1 (after >= 2 twips), the offset from row(top) is independent of top's fraction.
		expect(baseline(590.0, 105.408, 85.579, 2 / 2.4) - 590).toBe(86);
		expect(baseline(591.25, 105.408, 85.579, 2 / 2.4) - 591).toBe(86);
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

	it('uses the printer position for a text margin halfway between device columns', () => {
		const marginPx = (1134 / 20) * (4 / 3);
		const widthPx = (11906 / 20) * (4 / 3);
		expect(wordPdfLineXPx({}, {}, marginPx, widthPx) * 0.75).toBeCloseTo(56.64, 6);
	});

	it('subtracts the rounded right-aligned span from the printer edge', () => {
		// The native Word PDF for tdf134264 places four Garamond digits at 501.94 pt.
		// Each digit is 0.46875 em at 12 pt, giving a span of exactly 187.5 device columns.
		const widthPx = 11906 / 20 / 0.75;
		const contentPx = (11906 - 2 * 1418) / 20 / 0.75;
		const fragmentXPx = contentPx - (4 * 0.46875 * 12) / 0.75;
		const leftPx = 1418 / 20 / 0.75;
		const x = wordPdfLineXPx(
			{ rightAlignEdgePx: contentPx },
			{ xPx: fragmentXPx },
			leftPx + fragmentXPx,
			widthPx,
		);
		expect(x * 0.75).toBeCloseTo(501.94, 6);
	});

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

	it.each([
		[1122, 56.16],
		[1134, 56.64],
		[1146, 57.36],
		[1158, 57.84],
		[1439, 72.024],
	])('starts an A4 line at the Word column for a %d twip indent', (twips, points) => {
		expect(pdfX(twips / 2.4, 11906 / 20)).toBeCloseTo(points, 3);
	});

	it('writes the RTL line origins from the Word gutter and alignment controls', () => {
		const pageWidthPx = 8391 / 15;
		const origin = 24;
		const rightPx = (8391 - 2 * 360 - 1080) / 15;
		const width = 22.10205078125 / 0.75;
		const left = { rightToLeft: true } as const;
		expect(wordPdfLineXPx(left, { xPx: 0 }, origin, pageWidthPx) * 0.75).toBeCloseTo(18.12, 2);
		for (const [kind, word] of [
			['center', 171.89],
			['right', 325.66],
		] as const) {
			const line = {
				...left,
				horizontalAlignment: { kind, leftPx: 0, rightPx, textWidthPx: width },
			};
			const xPx = (rightPx - width) / (kind === 'center' ? 2 : 1);
			expect(wordPdfLineXPx(line, { xPx }, origin + xPx, pageWidthPx) * 0.75).toBeCloseTo(word, 2);
		}
	});

	it('moves the rest of a line with its first fragment', () => {
		const line = {};
		const widthPx = (11906 / 20) * (4 / 3);
		const start = wordPdfLineXPx(line, {}, 94.4667, widthPx);
		expect(wordPdfLineXPx(line, {}, 200.25, widthPx) - 200.25).toBeCloseTo(start - 94.4667, 9);
	});
});
