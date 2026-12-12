import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutFloat, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, floats?: LayoutFloat[]): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: id }],
	...(floats ? { floats } : {}),
});
const box = (wrap: string, offsetYPx: number): LayoutFloat => ({
	partName: 'word/media/a.png',
	contentType: 'image/png',
	widthPx: 400,
	heightPx: 80,
	wrap,
	...(wrap === 'square' ? { wrapText: 'bothSides' } : {}),
	relativeFromH: 'margin',
	relativeFromV: 'paragraph',
	offsetXPx: 0,
	offsetYPx,
});

// R-ancre-bas-2 (Word 16, mode 15; M-76 p. 3): a paragraph at 580 px into the body holds a box
// 400 px below it, past the bottom margin or the paper. Word keeps the paragraph on its page and
// moves the box up to end at the bottom margin, for square and top-and-bottom wrapping alike.
describe('a box positioned far below its paragraph near the page bottom', () => {
	it.each([
		['square', 400],
		['topAndBottom', 400],
		['square', 250],
	])('moves the %s box (%d px down) up to the bottom margin', (wrap, offset) => {
		const filler = Array.from({ length: 29 }, (_, index) => paragraph(`f${index}`));
		const { pages } = layoutDocument(
			{
				sections: [
					{
						page,
						keepWrappingFloatsAboveBottomMargin: true,
						blocks: [...filler, paragraph('anchor', [box(wrap, offset)])],
					},
				],
			},
			measurer,
		);
		expect(pages).toHaveLength(1);
		const float = pages[0]!.floats![0]!;
		expect(float.yPx + float.heightPx).toBeCloseTo(900);
	});
});
