import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutFloat, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import { clearOfOverlaps } from './float-overlap';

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
const box = (wrap: string, offsetYPx: number, heightPx = 80): LayoutFloat => ({
	partName: 'word/media/a.png',
	contentType: 'image/png',
	widthPx: 400,
	heightPx,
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

const layoutAnchor = (fillers: number, floats: LayoutFloat[]) =>
	layoutDocument(
		{
			sections: [
				{
					page,
					keepWrappingFloatsAboveBottomMargin: true,
					blocks: [
						...Array.from({ length: fillers }, (_, index) => paragraph(`f${index}`)),
						paragraph('anchor', floats),
					],
				},
			],
		},
		measurer,
	).pages;
const anchorPage = (pages: ReturnType<typeof layoutAnchor>) =>
	pages.findIndex((sheet) =>
		sheet.columns.some((column) => column.blocks.some((block) => block.blockId === 'anchor')),
	);
const noOverlap = (float: LayoutFloat): LayoutFloat => ({ ...float, allowOverlap: false });

// Two 400 px boxes in a 600 px column from the same anchor and offset, which may not overlap:
// they cannot both end at the bottom margin. Word stacks the second above the first
// (fixtures/anchored-box-bottom-margin, two-square-* and two-top-bottom-*).
describe('two wide boxes of one paragraph raised to the bottom margin', () => {
	it.each(['square', 'topAndBottom'])('stacks the second %s box above the first', (wrap) => {
		const pages = layoutAnchor(29, [noOverlap(box(wrap, 250, 60)), noOverlap(box(wrap, 250, 60))]);
		expect(pages).toHaveLength(1);
		const [first, second] = pages[0]!.floats!;
		expect(first!.yPx + first!.heightPx).toBeCloseTo(900);
		expect(second!.yPx + second!.heightPx).toBeCloseTo(first!.yPx);
	});

	it('keeps the paragraph when a stacked square box rises beside its text', () => {
		// The anchor ends at 760 px: the second box starts above that, and text wraps beside it.
		const pages = layoutAnchor(32, [noOverlap(box('square', 250)), noOverlap(box('square', 250))]);
		expect(anchorPage(pages)).toBe(0);
		const [first, second] = pages[0]!.floats!;
		expect(first!.yPx).toBeCloseTo(820);
		expect(second!.yPx).toBeCloseTo(740);
	});

	it('moves the paragraph when a stacked top-and-bottom box would rise above its bottom', () => {
		const pages = layoutAnchor(32, [
			noOverlap(box('topAndBottom', 250)),
			noOverlap(box('topAndBottom', 250)),
		]);
		expect(anchorPage(pages)).toBe(1);
		expect(pages[0]!.floats ?? []).toHaveLength(0);
		expect(pages[1]!.floats).toHaveLength(2);
	});

	it.each(['square', 'topAndBottom'])(
		'never leaves a %s box below the bottom margin on its anchor page',
		(wrap) => {
			for (let fillers = 20; fillers <= 36; fillers++)
				for (const offset of [0, 120, 250, 400]) {
					const pages = layoutAnchor(fillers, [
						noOverlap(box(wrap, offset)),
						noOverlap(box(wrap, Math.max(0, offset - 60))),
					]);
					const anchor = anchorPage(pages);
					for (const [index, sheet] of pages.entries())
						for (const float of sheet.floats ?? []) {
							expect(index).toBe(anchor);
							expect(float.yPx + float.heightPx).toBeLessThanOrEqual(900 + 0.1);
						}
				}
		},
	);
});

describe('clearing a box kept above the bottom margin', () => {
	const blocker = { xPx: 100, yPx: 820, widthPx: 400, heightPx: 80, allowOverlap: false as const };
	const moving = { xPx: 100, yPx: 800, widthPx: 400, heightPx: 80 };

	it('moves it above the blocker when below would pass the margin', () => {
		expect(clearOfOverlaps(moving, undefined, [blocker], 700, 900).yPx).toBeCloseTo(740);
	});

	it('moves it below the blocker without a margin to keep', () => {
		expect(clearOfOverlaps(moving, undefined, [blocker], 700).yPx).toBeGreaterThan(890);
	});

	it('keeps rising past a stack instead of falling back between two boxes', () => {
		const upper = { ...blocker, yPx: 740 };
		expect(clearOfOverlaps(moving, undefined, [blocker, upper], 700, 900).yPx).toBeCloseTo(660);
	});
});
