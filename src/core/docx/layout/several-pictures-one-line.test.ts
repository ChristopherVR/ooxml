import { describe, expect, it } from 'vitest';
import { signedTwips } from '../index';
import type { LayoutParagraph } from './index';
import { layoutParagraph, type LineHole } from './paragraph-layout';
import { lineBoxesFor, type Exclusion } from './wrap';

// ECMA-376 20.4.2.17 `wrapText="bothSides"`: text wraps around both sides of the object. Several
// such pictures on one line leave a strip between each pair.
const picture = (xPx: number, widthPx: number, extra: Partial<Exclusion> = {}): Exclusion => ({
	xPx,
	yPx: 0,
	widthPx,
	heightPx: 40,
	topAndBottom: false,
	bothSides: true,
	...extra,
});
const at0 = (...exclusions: Exclusion[]) => lineBoxesFor(exclusions, 0, 0, 600)(0, 20);

describe('the strips several pictures leave on a line', () => {
	it('keeps every strip that is wide enough, whatever the order of the pictures', () => {
		expect(at0(picture(400, 100), picture(100, 100))).toMatchObject({
			leftInsetPx: 0,
			rightInsetPx: 0,
			gapBeforePx: 0,
			holes: [
				{ startPx: 100, endPx: 200 },
				{ startPx: 400, endPx: 500 },
			],
		});
	});

	it('joins two pictures with too little space between them', () => {
		expect(at0(picture(100, 100), picture(230, 100)).holes).toEqual([{ startPx: 100, endPx: 330 }]);
	});

	it('starts after a picture at the margin and still runs past the next one', () => {
		const box = at0(picture(0, 100), picture(250, 100));
		expect(box).toMatchObject({ leftInsetPx: 100, rightInsetPx: 0 });
		expect(box.holes).toEqual([{ startPx: 250, endPx: 350 }]);
	});

	it('moves the line down when no strip is wide enough', () => {
		// 20 px at the left, 10 px between the two others and none at the right.
		const box = at0(
			picture(0, 40),
			picture(60, 240, { heightPx: 30 }),
			picture(310, 290, { bothSides: false }),
		);
		expect(box.holes).toBeUndefined();
		expect(box.gapBeforePx).toBe(30);
	});

	it('leaves floating tables on the larger side of each', () => {
		const box = at0(picture(100, 100, { fromTable: true }), picture(400, 100, { fromTable: true }));
		expect(box.holes).toBeUndefined();
	});
});

describe('a line that runs past several pictures', () => {
	const lay = (text: string, holes: LineHole[], extra: Partial<LayoutParagraph> = {}) =>
		layoutParagraph(
			{ kind: 'paragraph', id: 'p', runs: [{ text }], ...extra },
			300,
			{ widthOf: (value) => [...value].length * 10, lineHeightOf: () => 20 },
			() => {},
			() => ({ leftInsetPx: 0, rightInsetPx: 0, gapBeforePx: 0, holes }),
		).lines.map((line) =>
			line.fragments.filter((part) => part.text.trim()).map((part) => [part.text, part.xPx]),
		);
	const holes = [
		{ startPx: 50, endPx: 100 },
		{ startPx: 160, endPx: 200 },
	];

	// Every character is 10 px wide.
	it('fills the strips from left to right', () => {
		expect(lay('aaaa bbbb cc dd', holes)).toEqual([
			[
				['aaaa', 0],
				['bbbb', 100],
				['cc', 200],
				['dd', 230],
			],
		]);
	});

	it('skips a strip that is too narrow for the next word', () => {
		expect(lay('aaaa bbbbbbbb', holes)).toEqual([
			[
				['aaaa', 0],
				['bbbbbbbb', 200],
			],
		]);
	});

	it('aligns the text in each strip', () => {
		expect(lay('aaaa bbbb cc dd', holes, { align: 'right' })).toEqual([
			[
				['aaaa', 10],
				['bbbb', 120],
				['cc', 250],
				['dd', 280],
			],
		]);
	});

	it('fills the strips of a right-to-left line from right to left', () => {
		const words = [
			'\u05d0\u05d0\u05d0\u05d0',
			'\u05d1\u05d1\u05d1\u05d1',
			'\u05d2\u05d2',
			'\u05d3\u05d3',
		];
		expect(lay(words.join(' '), holes, { direction: 'rtl' })).toEqual([
			[
				[words[3], 110],
				[words[2], 140],
				[words[1], 210],
				[words[0], 260],
			],
		]);
		// Text that ends before the first picture stays at its right.
		expect(lay(words[2]!, holes, { direction: 'rtl' })).toEqual([[[words[2], 280]]]);
	});

	it('orders right-to-left words in each strip of a left-to-right line', () => {
		expect(lay('aaaa \u05d1\u05d1 \u05d2\u05d2', holes)).toEqual([
			[
				['aaaa', 0],
				['\u05d2\u05d2', 100],
				['\u05d1\u05d1', 130],
			],
		]);
	});

	it('ignores a picture that lies in the indent', () => {
		expect(
			lay('aaaa bb', [{ startPx: 10, endPx: 40 }], { indentLeftTwips: signedTwips(900) }),
		).toEqual([
			[
				['aaaa', 60],
				['bb', 110],
			],
		]);
	});
});
