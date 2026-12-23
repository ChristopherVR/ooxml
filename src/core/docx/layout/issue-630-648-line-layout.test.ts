import { expect, it } from 'vitest';
import { layoutParagraph, type LayoutParagraph, type LayoutRun, type TextMeasurer } from './index';
import { at } from './test-helpers';
import { signedTwips, twips } from '../index';

const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: (font) => font.sizePx * (font.family === 'Symbol' ? 1.23 : 1.2),
	ascentOf: (font) => font.sizePx * (font.family === 'Symbol' ? 1.01 : 0.99),
};
const noop = () => {};
const paragraph = (
	runs: LayoutRun[],
	overrides: Partial<LayoutParagraph> = {},
): LayoutParagraph => ({
	id: 'p',
	kind: 'paragraph',
	runs,
	...overrides,
});
const lineTexts = ({ lines }: ReturnType<typeof layoutParagraph>) =>
	lines.map(({ fragments }) => fragments.map(({ text }) => text).join(''));
const emptyLineFont = { family: 'Text', sizePx: 12 };

// Without the space before the picture, the left segment is 40 px and the right is 60 px.
it.each([
	['left', 0, 90],
	['center', 5, 95],
	['right', 10, 100],
] as const)('aligns each part of a split line independently (%s, #630)', (align, left, right) => {
	const result = layoutParagraph(
		paragraph([{ text: 'aaaa bbb cc' }], { align }),
		160,
		measurer,
		noop,
		() => ({
			leftInsetPx: 0,
			rightInsetPx: 0,
			gapBeforePx: 0,
			holes: [{ startPx: 50, endPx: 90 }],
		}),
	);
	expect(result.lines).toHaveLength(1);
	const glyphs = at(result.lines, 0).fragments.filter(({ text }) => text.trim());
	expect(glyphs.map(({ text, xPx }) => [text, xPx])).toEqual([
		['aaaa', left],
		['bbb', right],
		['cc', right + 40],
	]);
});

it.each([100, 104, 108, 128])(
	'keeps a space and nonbreaking hyphen with the previous word at %d px (#631)',
	(width) => {
		const options = { align: 'justify' } as const;
		const run = { text: 'aaaa bbbb ' };
		const protectedText = paragraph([run, { text: '\u2011 cc' }], options);
		const control = paragraph([run, { text: '- cc' }], options);
		expect(lineTexts(layoutParagraph(protectedText, width, measurer, noop))).toEqual([
			'aaaa',
			'bbbb - cc',
		]);
		expect(lineTexts(layoutParagraph(control, width, measurer, noop))[0]).toMatch(/^aaaa bbbb/);
	},
);

// Word 16 squeezes a justified line to keep a word, a spaced nonbreaking hyphen and the next word
// together, as it does for plain words (a 10 pt line: the same squeeze as with a letter in its place).
it('squeezes a justified line to keep a word joined by a nonbreaking hyphen', () => {
	const options = { align: 'justify' } as const;
	const run = { text: 'aaaa bbbb ' };
	const protectedText = paragraph([run, { text: '\u2011 cc' }], options);
	const control = paragraph([run, { text: '- cc' }], options);
	expect(lineTexts(layoutParagraph(protectedText, 135, measurer, noop))).toEqual([
		'aaaa bbbb - cc',
	]);
	expect(lineTexts(layoutParagraph(control, 135, measurer, noop))).toEqual(['aaaa bbbb - cc']);
});

it('squeezes the whole preceding space run to keep a short word (#635)', () => {
	const runs = [{ text: 'aaaa bbbb          cc dddddddd' }];
	const result = layoutParagraph(paragraph(runs, { align: 'justify' }), 190, measurer, noop);
	expect(lineTexts(result)).toEqual(['aaaa bbbb          cc', 'dddddddd']);
	const last = at(result.lines, 0).fragments.at(-1)!;
	expect(last.xPx + last.widthPx).toBeCloseTo(190);
	expect(lineTexts(layoutParagraph(paragraph(runs), 190, measurer, noop))[0]).toBe('aaaa bbbb');
});

it.each([0, 0.2, 0.55])('accepts a list suffix stop %d px after the label (#638)', (gap) => {
	const options = {
		indentLeftTwips: signedTwips(720),
		hangingTwips: twips(360),
		tabStops: [{ posPx: 34 + gap, align: 'left' as const }],
	};
	const marker = {
		text: '1\t',
		synthetic: true,
		marker: { length: 1, alignment: 'left' as const },
	};
	const withMarker = layoutParagraph(
		paragraph([marker, { text: 'item' }], options),
		200,
		measurer,
		noop,
	);
	expect(at(at(withMarker.lines, 0).fragments, 2).xPx).toBeCloseTo(34 + gap);
});

it('gives an empty numbered item the same line height as one with the mark’s text (#632)', () => {
	const marker = {
		text: '1.\t',
		fontSizePt: 14,
		synthetic: true,
		marker: { length: 2, alignment: 'left' as const },
	};
	const sizeOf = (runs: LayoutRun[]) =>
		at(layoutParagraph(paragraph(runs, { emptyLineFont }), 300, measurer, noop).lines, 0).heightPx;
	expect(sizeOf([marker])).toBeCloseTo(sizeOf([marker, { text: 'item', fontSizePt: 9 }]));
});

it('takes the ascent of the Symbol bullet and the descent of the text (#645)', () => {
	const marker = {
		text: '\uf0b7\t',
		fontFamily: 'Symbol',
		fontSizePt: 9,
		synthetic: true,
		marker: { length: 1, alignment: 'left' as const },
	};
	const result = layoutParagraph(
		paragraph([marker, { text: 'item', fontSizePt: 9 }]),
		300,
		measurer,
		noop,
	);
	expect(at(result.lines, 0).heightPx).toBeCloseTo(12 * (1.01 + 1.2 - 0.99));
});

// 3395: a picture bullet (w:lvlPicBulletId) whose level font is Symbol. Word draws the picture with
// its bottom on the baseline and does not take the line height of the font it replaces, so the
// line is no taller than a line of the text.
it('does not size a line to the font of a picture bullet', () => {
	const marker = {
		text: '\uf0b7\t',
		fontFamily: 'Symbol',
		fontSizePt: 9,
		synthetic: true,
		marker: {
			length: 1,
			alignment: 'left' as const,
			widthPx: 9,
			picture: {
				partName: '/word/media/image1.gif',
				contentType: 'image/gif',
				widthPx: 9,
				heightPx: 9,
			},
		},
	};
	const sizeOf = (runs: LayoutRun[]) =>
		at(layoutParagraph(paragraph(runs), 300, measurer, noop).lines, 0).heightPx;
	expect(sizeOf([marker, { text: 'item', fontSizePt: 9 }])).toBeCloseTo(
		sizeOf([{ text: 'item', fontSizePt: 9 }]),
	);
	// A picture taller than the text still raises the line, from the baseline.
	const tall = {
		...marker,
		marker: { ...marker.marker, picture: { ...marker.marker.picture, heightPx: 30 } },
	};
	expect(sizeOf([tall, { text: 'item', fontSizePt: 9 }])).toBeCloseTo(30 + 12 * (1.2 - 0.99));
});

it('spaces a line its Symbol bullet raises from the text, adding only the overflow (M-111)', () => {
	const marker = {
		text: '\uf0b7\t',
		fontFamily: 'Symbol',
		fontSizePt: 9,
		synthetic: true,
		marker: { length: 1, alignment: 'left' as const },
	};
	const result = layoutParagraph(
		paragraph([marker, { text: 'item', fontSizePt: 9 }], {
			lineSpacingTwips: signedTwips(288),
			lineSpacingRule: 'auto',
		}),
		300,
		measurer,
		noop,
	);
	// Word: the 1.2 multiple of the text's 12 * 1.2 px line, plus the bullet's ascent over the text's.
	expect(at(result.lines, 0).heightPx).toBeCloseTo(12 * 1.2 * 1.2 + 12 * (1.01 - 0.99));
});

it.each(['  ', '\t', '  \t '])(
	'sizes a whitespace-only line to the paragraph mark (%j, #648)',
	(text) => {
		const sizeOf = (runs: LayoutRun[]) =>
			at(layoutParagraph(paragraph(runs, { emptyLineFont }), 200, measurer, noop).lines, 0)
				.heightPx;
		expect(sizeOf([{ text, fontSizePt: 20 }])).toBeCloseTo(sizeOf([]));
	},
);
