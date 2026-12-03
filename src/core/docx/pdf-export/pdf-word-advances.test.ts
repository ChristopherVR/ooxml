import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { PdfFontSet } from '../../pdf/write/pdf-embedded-font';
import type { LayoutLine } from '../layout/result';
import { roundWordPdfAdvance } from './pdf-units';
import {
	wordFragmentPlacement,
	wordGlyphAdvances,
	wordPdfCharacterSpacing,
	wordPdfTjOffsets,
} from './pdf-word-advances';

describe("Word's 1/600 inch glyph advances (wordGlyphAdvances, #382)", () => {
	it('snaps complete 1,024-row chunks and leaves a trailing partial chunk unsnapped', () => {
		// Times New Roman 9 pt 'n': nominal = 37.5 rows, drawn ppem = 75 -> base = 38.
		// floor(1024 / 37.5) = 27 glyphs per chunk -> 27 * 37.5 = 1012.5 -> snaps to 1013 rows.
		const nominal = Array.from({ length: 40 }, () => 37.5);
		const base = Array.from({ length: 40 }, () => 38);
		const adv = wordGlyphAdvances(nominal, base);
		const chunk0 = adv.slice(0, 27).reduce((sum, value) => sum + value, 0);
		expect(chunk0).toBe(1013);
		// Trailing incomplete chunk (13 glyphs): final glyph keeps its base advance (38), not snapped.
		expect(adv[39]).toBe(38);
	});

	it('scales the nominal target at the end of a complete chunk', () => {
		// In tdf119908_smart_hyphenation, the Word PDF places the "t" in "right"
		// 1,021 device rows from the line origin. The preceding nominal span is 1,020.4915.
		const widths = [
			1251, 1024, 909, 682, 1024, 1024, 1024, 909, 512, 1024, 909, 797, 512, 569, 1024, 909, 512,
			682, 569, 1024, 1024, 569,
		];
		const nominal = widths.map((width) => ((width / 2048) * 14 * 600) / 72);
		const base = widths.map((width) => Math.round((width / 2048) * 117));
		const advances = wordGlyphAdvances(nominal, base);
		expect(advances.slice(0, 21).reduce((sum, advance) => sum + advance, 0)).toBe(1021);
	});

	it('uses the next glyph right edge (2-row rule) on mixed strings', () => {
		// Arial 11 pt (ppem = 92, nominal = 91.667 rows/em): 'm' (1706/2048) has nom=76.36, base=77;
		// 'i' (455/2048) has nom=20.36, base=20.
		// In "mmmmmm", 'm'+'m' reaches +1.28 rows immediately and +2 on the second pair, shrinking 'm'.
		const mNom = (1706 / 2048) * ((11 * 600) / 72);
		const iNom = (455 / 2048) * ((11 * 600) / 72);
		const mBase = Math.round((1706 / 2048) * 92);
		const iBase = Math.round((455 / 2048) * 92);
		const mm = wordGlyphAdvances(
			Array.from({ length: 6 }, () => mNom),
			Array.from({ length: 6 }, () => mBase),
		);
		expect(mm.slice(0, 5)).toEqual([77, 76, 76, 77, 76]);

		// In "mimimi...", 'm' followed by 'i' has a smaller right-edge overshoot, so 'i' shrinks (20 -> 19)
		// before 'm' ever does, matching Word 16's PDF.
		const altNom = Array.from({ length: 16 }, (_, index) => (index % 2 === 0 ? mNom : iNom));
		const altBase = Array.from({ length: 16 }, (_, index) => (index % 2 === 0 ? mBase : iBase));
		const alt = wordGlyphAdvances(altNom, altBase);
		expect(alt[0]).toBe(77);
		expect(alt[7]).toBe(19);
		expect(alt.filter((value, index) => index % 2 === 0 && value < 77)).toEqual([]);
	});
});

describe("Word's PDF TJ writer (wordPdfTjOffsets, #382 & #415)", () => {
	it('carries drift of exactly three thousandths of an em into the next glyph', () => {
		// Liberation Serif 12 pt "Insert" from the native Word PDF for fdo112025-insert.
		const advances = [33, 50, 39, 44, 33, 28];
		const widths = [333, 500, 389, 444, 333, 278];
		expect(wordPdfTjOffsets(advances, widths, 16).offsets).toEqual([0, 0, 0, 6, 0, 0]);
	});

	it('accumulates drift until 0.25 rows, truncates (accEm + 0.5) and resets', () => {
		// First 13 glyphs of Calibri 12 pt "Lorem ipsum d" from Word 16's glyph-positions.pdf:
		// drawSize = 12 pt = 16 CSS px (10/1000 em per row).
		const adv = [42, 53, 35, 50, 80, 23, 22, 53, 39, 53, 80, 22, 53];
		const widths = [420, 527, 349, 498, 799, 226, 230, 525, 391, 525, 799, 226, 525];
		const { offsets } = wordPdfTjOffsets(adv, widths, 16);
		expect(offsets).toEqual([0, 0, -3, 0, 0, -6, 10, -4, 0, -3, 0, 5, -4]);
	});

	it('matches Word 16 TJ offsets on a compressed Arial 11.04 pt run (#415)', () => {
		// "o o o o" compressed by 3 rows on 'o' and space share + 3 rows on ' ':
		const adv = [48, 18, 48, 18, 49, 18];
		const widths = [556, 278, 556, 278, 556, 278];
		const drawPx = (11.04 * 96) / 72;
		const { offsets } = wordPdfTjOffsets(adv, widths, drawPx);
		expect(offsets).toEqual([34, 82, 34, 82, 23, 82]);
	});

	it('emits no TJ when |trunc(accEm + 0.5)| < 2 at large sizes', () => {
		// At 70.56 pt (94.08 CSS px), a 0.3 row difference is only 0.5/1000 em -> TJ stays 0.
		const { offsets } = wordPdfTjOffsets([300, 300], [511, 511], (70.56 * 96) / 72);
		expect(offsets).toEqual([0, 0]);
	});
});

it('rounds the extra justification separately from the drawn space glyph', () => {
	const data = readFileSync(
		new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
	);
	const fontFamily = 'Calibri';
	const fonts = new PdfFontSet([{ data, family: fontFamily }], {
		roundWidths: roundWordPdfAdvance,
	});
	const face = fonts.pick(fontFamily, false, false, 'had not')!;
	const fontSizePt = 13.5;
	const word = {
		text: 'had',
		xPx: 0,
		widthPx: face.width('had') * 18,
		runIndex: 0,
		fontFamily,
		fontSizePt,
	};
	const gap = 28.33 / 6.25;
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 22,
		sourceStart: 0,
		sourceEnd: 7,
		justifyAlign: true,
		fragments: [
			word,
			{ ...word, text: ' ', xPx: word.widthPx, widthPx: gap },
			{ ...word, text: 'not', xPx: word.widthPx + gap, widthPx: face.width('not') * 18 },
		],
	};
	// Word's tdf121111_fillStyleNone PDF advances the first space with a -27 adjustment.
	expect(wordFragmentPlacement(line, word, 100.34 / 0.75, fonts)?.adjustments[3]).toBe(-27);
});

describe('Word PDF uniform character spacing', () => {
	it('uses a single sub-threshold correction for two glyphs and consistent gaps', () => {
		const drawPx = 12;
		expect(wordPdfCharacterSpacing([40, 70], [532, 900], drawPx, 0, 2)).toBeCloseTo(0.016);
		expect(wordPdfCharacterSpacing([40, 40, 40], [532, 533, 532], drawPx, 0, 3)).toBeCloseTo(0.016);
	});
	it('leaves varying device gaps to the TJ adjustments', () => {
		expect(wordPdfCharacterSpacing([40, 41, 40], [532, 532, 532], 12, 0, 3)).toBeUndefined();
	});

	it('keeps base character spacing alongside occasional device-row corrections', () => {
		const data = readFileSync(
			new URL('./__fixtures__/fonts/LiberationSerif-Regular.subset.ttf', import.meta.url),
		);
		const family = 'Liberation Serif';
		const fonts = new PdfFontSet([{ data, family }]);
		const text = 'i'.repeat(24);
		const face = fonts.pick(family, false, false, text)!;
		const fragment = {
			text,
			runIndex: 0,
			xPx: 0,
			widthPx: face.width(text) * 12,
			fontFamily: family,
			fontSizePt: 9,
		};
		const line: LayoutLine = {
			yPx: 0,
			heightPx: 12,
			fragments: [fragment],
			sourceStart: 0,
			sourceEnd: text.length,
		};
		const placement = wordFragmentPlacement(line, fragment, 0, fonts);
		// Native Word's metrically equivalent Times New Roman run uses 0.018 pt Tc and three 13 TJ offsets.
		expect(placement?.characterSpacingPx).toBeCloseTo(0.024);
		expect(
			placement?.adjustments
				.map((value, index) => (value ? [index, value] : undefined))
				.filter(Boolean),
		).toEqual([
			[8, 13],
			[14, 13],
			[20, 13],
		]);
	});
});

it('carries a kerned pair through the advance of the next word', () => {
	const data = readFileSync(
		new URL('./__fixtures__/fonts/LiberationSerif-Regular.subset.ttf', import.meta.url),
	);
	const family = 'Liberation Serif';
	const fonts = new PdfFontSet([{ data, family }], {
		pairKerning: (font) => {
			const f = font.glyphFor(102);
			return (left, right) => (left === f && right === f ? -37 : 0);
		},
	});
	const face = fonts.pick(family, false, false, 'offence office off')!;
	const fontSizePt = 14;
	const sizePx = fontSizePt / 0.75;
	let xPx = 0;
	const fragments = ['offence', ' ', 'office', ' ', 'off'].map((text, runIndex) => {
		const kern = text.includes('ff') ? -37 / 2048 : 0;
		const widthPx = (face.width(text) + kern) * sizePx;
		const fragment = {
			text,
			runIndex,
			xPx,
			widthPx,
			fontFamily: family,
			fontSizePt,
			kerningThresholdPt: 1,
		};
		xPx += widthPx;
		return fragment;
	});
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		fragments,
		sourceStart: 0,
		sourceEnd: 18,
	};
	const first = wordFragmentPlacement(line, fragments[0]!, 70.824 / 0.75, fonts);
	const second = wordFragmentPlacement(
		line,
		fragments[2]!,
		70.824 / 0.75 + fragments[2]!.xPx,
		fonts,
	);
	// Word's native Times New Roman probe uses the same advances and one kerned ff in each word.
	expect(first?.adjustments).toEqual([-3, 17, 0, 8, -3, 0, 0, 10]);
	expect((second?.xPx ?? 0) * 0.75).toBeCloseTo(116.01876, 4);
});

it.each(['legacy', 'modern'] as const)(
	'rounds a kerned Calibri advance in %s mode',
	(generation) => {
		const data = readFileSync(
			new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
		);
		const fontFamily = 'Calibri';
		const text = 'xte';
		const fonts = new PdfFontSet([{ data, family: fontFamily }], {
			roundWidths: roundWordPdfAdvance,
			pairKerning: (font) => {
				const x = font.glyphFor(120);
				const t = font.glyphFor(116);
				const e = font.glyphFor(101);
				return (left, right) => {
					if (left === x && right === t) return 6;
					if (left === t && right === e) return -22;
					return 0;
				};
			},
		});
		const face = fonts.pick(fontFamily, false, false, text)!;
		const fragment = {
			text,
			runIndex: 0,
			xPx: 0,
			widthPx: (face.width(text) + (6 - 22) / 2048) * 16,
			fontFamily,
			fontSizePt: 12,
			kerningThresholdPt: 1,
		};
		const line: LayoutLine = {
			yPx: 0,
			heightPx: 16,
			fragments: [fragment],
			sourceStart: 0,
			sourceEnd: text.length,
		};
		const offsets = wordFragmentPlacement(line, fragment, 0, fonts, 0, 816, 1056, generation);
		// Both Word controls advance x by 5.268 pt and t by 3.84 pt.
		expect(offsets?.adjustments.slice(0, -1)).toEqual([-6, 15]);
	},
);

it('matches native character spacing and the line-end highlight edge', () => {
	const data = readFileSync(
		new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
	);
	const fontFamily = 'Carlito';
	const fontSizePt = 11;
	const fonts = new PdfFontSet([{ data, family: fontFamily }]);
	const widthPx = (fonts.pick(fontFamily, false, false, 'Text')!.width('Text') * fontSizePt) / 0.75;
	const fragments = Array.from({ length: 18 }, (_, runIndex) => ({
		text: 'Text',
		runIndex,
		xPx: runIndex * widthPx,
		widthPx,
		fontFamily,
		fontSizePt,
		background: runIndex % 2 ? '#0000ff' : '#ff0000',
		textRunProperties: String(runIndex),
	}));
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		fragments,
		sourceStart: 0,
		sourceEnd: 72,
	};
	const x = 70.8 / 0.75;
	const placement = (i: number) => {
		const fragment = fragments[i]!;
		return wordFragmentPlacement(line, fragment, x + fragment.xPx, fonts, x, 816, 1056);
	};
	expect((placement(0)?.characterSpacingPx ?? 0) * 0.75).toBeCloseTo(0.0235, 4);
	expect(placement(17)?.backgroundColumns?.end).toBe(3483);
});

it('places the native adjustment before m when its device advance rounds through a half row', () => {
	const data = readFileSync(
		new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
	);
	const fontFamily = 'Carlito';
	const fontSizePt = 11;
	const fonts = new PdfFontSet([{ data, family: fontFamily }], {
		roundWidths: roundWordPdfAdvance,
	});
	const text = 'Text below image';
	const face = fonts.pick(fontFamily, false, false, text)!;
	const fragment = {
		text,
		runIndex: 0,
		xPx: 0,
		widthPx: (face.width(text) * fontSizePt) / 0.75,
		fontFamily,
		fontSizePt,
	};
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		fragments: [fragment],
		sourceStart: 0,
		sourceEnd: text.length,
	};
	// In Word's tdf99135 PDF the offsets after i and m are 13 and -4.
	expect(wordFragmentPlacement(line, fragment, 96, fonts)?.adjustments.slice(-5)).toEqual([
		13, -4, 0, 4, 0,
	]);
});

it('snaps a list run after its tab and breaks the advance chunk before the rounded limit', () => {
	const data = readFileSync(
		new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
	);
	const fontFamily = 'Carlito';
	const fontSizePt = 11;
	const fonts = new PdfFontSet([{ data, family: fontFamily }], {
		roundWidths: roundWordPdfAdvance,
	});
	const text = 'Nunc viverra imperdiet enim. Fusce est. Vivamus a tellus.';
	const face = fonts.pick(fontFamily, false, false, text)!;
	const fragment = {
		text,
		runIndex: 1,
		xPx: 48,
		widthPx: (face.width(text) * fontSizePt) / 0.75,
		fontFamily,
		fontSizePt,
	};
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		textIndentPx: 24,
		sourceStart: 0,
		sourceEnd: text.length,
		fragments: [
			{ text: '1.', xPx: 24, widthPx: 11.136, runIndex: 0, fontFamily, fontSizePt },
			{ text: '', xPx: 35.136, widthPx: 12.864, runIndex: 0, tab: true },
			fragment,
		],
	};
	const paragraphX = 1417 / 15;
	const placement = wordFragmentPlacement(
		line,
		fragment,
		106.824 / 0.75,
		fonts,
		paragraphX,
		595.32 / 0.75,
		841.9 / 0.75,
	);
	expect((placement?.xPx ?? 0) * 0.75).toBeCloseTo(106.82, 4);
	// Word places the 11-unit TJ adjustment between the two l glyphs in "tellus.".
	expect(placement?.adjustments.slice(-7)).toEqual([-3, 0, 11, 0, 5, 0, 0]);
});

it('starts a standalone dash on the Word printer grid', () => {
	const data = readFileSync(
		new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
	);
	const fontFamily = 'Carlito';
	const fonts = new PdfFontSet([{ data, family: fontFamily }]);
	const face = fonts.pick(fontFamily, false, false, 'RK - Risk / EH&S')!;
	const fontSizePt = 11;
	let left = 0;
	const fragments = ['RK', ' ', '-', ' ', 'Risk', ' ', '/', ' ', 'EH&S'].map((text) => {
		const widthPx = (face.width(text) * fontSizePt) / 0.75;
		const fragment = { text, runIndex: 0, xPx: left, widthPx, fontFamily, fontSizePt };
		left += widthPx;
		return fragment;
	});
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		fragments,
		sourceStart: 0,
		sourceEnd: 16,
	};
	const dash = fragments[2]!;
	const shift = 96;
	const placed = wordFragmentPlacement(
		line,
		dash,
		shift + dash.xPx,
		fonts,
		shift,
		595.32 / 0.75,
		841.92 / 0.75,
	);
	// Native Word places the Calibri dash in tdf134572 at 86.304 pt.
	expect((placed?.xPx ?? 0) * 0.75).toBeCloseTo(86.304, 4);
});

it('restarts the PDF matrix within a word at an authored hyphen', () => {
	const data = readFileSync(
		new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
	);
	const fontFamily = 'Carlito';
	const fonts = new PdfFontSet([{ data, family: fontFamily }]);
	const face = fonts.pick(fontFamily, false, false, 'first-second')!;
	const fontSizePt = 11;
	const width = (text: string) => (face.width(text) * fontSizePt) / 0.75;
	const first = {
		text: 'first-',
		xPx: 0,
		widthPx: width('first-'),
		runIndex: 0,
		fontFamily,
		fontSizePt,
	};
	const second = { ...first, text: 'second', xPx: first.widthPx, widthPx: width('second') };
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		fragments: [first, second],
		sourceStart: 0,
		sourceEnd: 12,
	};
	const place = (target: LayoutLine, fragment: typeof first) =>
		wordFragmentPlacement(
			target,
			fragment,
			96 + fragment.xPx,
			fonts,
			96,
			595.32 / 0.75,
			841.92 / 0.75,
		);
	const restart = place(line, first)?.matrixRestarts?.[0];
	expect(restart?.offset).toBe(5);
	// Native Word's Calibri control places the hyphen and the second half on new matrices.
	expect((restart?.xPx ?? 0) * 0.75).toBeCloseTo(89.784, 4);
	expect((place(line, second)?.xPx ?? 0) * 0.75).toBeCloseTo(93.144, 4);
	const wrapped: LayoutLine = { ...line, fragments: [first], sourceEnd: 5, autoHyphenated: true };
	expect(place(wrapped, first)?.matrixRestarts).toBeUndefined();
});

it('starts Word PDF matrices on the device grid across editing-session boundaries', () => {
	const data = readFileSync(
		new URL('./__fixtures__/fonts/LiberationSerif-Regular.subset.ttf', import.meta.url),
	);
	const family = 'Liberation Serif';
	const fonts = new PdfFontSet([{ data, family }]);
	const face = fonts.pick(family, false, false, 'Xxxx')!;
	let xPx = 0;
	const fragments = ['Xxxx', ' ', 'xxxx', ' ', 'xxxxx', ' ', 'xxxxxxx', ' ', 'xxxxxx'].map(
		(text, runIndex) => {
			const space = text === ' ';
			const widthPx = space ? 5.495028409090909 : face.width(text) * 16;
			const fragment = {
				text,
				runIndex,
				widthPx,
				xPx,
				fontFamily: family,
				fontSizePt: 12,
				...(space && { textRunProperties: '0009411E' }),
			};
			xPx += widthPx;
			return fragment;
		},
	);
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		fragments,
		sourceStart: 0,
		sourceEnd: fragments.reduce((length, fragment) => length + fragment.text.length, 0),
	};
	const leftMarginPx = 120;
	const pageWidthPx = 816;
	const positions = fragments
		.filter((fragment) => fragment.text.trim())
		.map(
			(fragment) =>
				wordFragmentPlacement(
					line,
					fragment,
					leftMarginPx + fragment.xPx,
					fonts,
					leftMarginPx,
					pageWidthPx,
				)!.xPx * 0.75,
		);
	// Word 16, Times New Roman 12 pt, 90 pt margins and a justified line with rsidR on the spaces.
	expect(positions.map((x) => x.toFixed(3))).toEqual([
		'90.024',
		'120.740',
		'148.820',
		'182.900',
		'229.130',
	]);
});

it('starts a bold face at the accumulated printer advance on a justified line', () => {
	const family = 'Liberation Sans';
	const fonts = new PdfFontSet(
		['Regular', 'Bold'].map((style) => ({
			family,
			bold: style === 'Bold',
			data: readFileSync(
				new URL(`./__fixtures__/fonts/LiberationSans-${style}.subset.ttf`, import.meta.url),
			),
		})),
	);
	const font = { fontFamily: family, fontSizePt: 11 };
	const indent = 47.266666666666666;
	const regular = { ...font, text: 'einer', xPx: indent, widthPx: 32.61328125, runIndex: 0 };
	const space = {
		...regular,
		text: ' ',
		xPx: indent + regular.widthPx,
		widthPx: 6.692224702380946,
	};
	const bold = {
		...font,
		text: 'zustimmenden',
		xPx: space.xPx + space.widthPx,
		widthPx: 102.68098958333331,
		runIndex: 1,
		bold: true,
	};
	const line: LayoutLine = {
		yPx: 0,
		heightPx: 16,
		fragments: [regular, space, bold],
		justifyAlign: true,
		textIndentPx: indent,
		sourceStart: 0,
		sourceEnd: regular.text.length + space.text.length + bold.text.length,
	};
	const left = 94.46666666666667;
	const start = wordFragmentPlacement(line, bold, left + bold.xPx, fonts, left, 793.76, 1122.56);
	// Liberation Sans supplies the same advances as the Arial text in Word's tdf164905 PDF.
	expect(start?.xPx).toBeCloseTo(135.74 / 0.75, 3);
});
