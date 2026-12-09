import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutBlock, LayoutFloat, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
// 2465: a wrapTight chart wider than the column, 0.15 pt above the top of its paragraph.
const chart = (wrap: string, offsetYPx: number): LayoutFloat => ({
	partName: 'word/media/a.png',
	contentType: 'image/png',
	widthPx: 628,
	heightPx: 265,
	relativeFromH: 'column',
	offsetXPx: 0,
	relativeFromV: 'paragraph',
	offsetYPx,
	wrap,
	wrapText: 'bothSides',
	wrapSidesPx: { left: 12, right: 12 },
});
const text = (id: string, lines = 1, floats?: LayoutFloat[]): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: Array.from({ length: lines }, () => 'x').join('\n') }],
	...(floats ? { floats } : {}),
});
const layout = (blocks: LayoutBlock[]) =>
	layoutDocument({ sections: [{ page, blocks }] }, measurer);
const firstLineTop = (result: ReturnType<typeof layout>, id: string) => {
	for (const [index, sheet] of result.pages.entries())
		for (const block of sheet.columns[0]!.blocks)
			if (block.blockId === id && block.kind === 'paragraph')
				return { page: index, y: block.yPx + (block.lines[0]?.yPx ?? 0) };
	return undefined;
};

describe('a wrapped picture that fills the column from the top of its paragraph', () => {
	it.each(['tight', 'square', 'through'])('puts the paragraph text under a %s picture', (wrap) => {
		const result = layout([
			text('before', 30),
			text('anchor', 1, [chart(wrap, -0.2)]),
			text('after'),
		]);
		// Low on the page, where the picture's wrap from an earlier pass must not be reused: the text
		// starts under the picture placed in this pass (Word: 2465 p. 3, line under the chart).
		const anchor = firstLineTop(result, 'anchor');
		const floats = result.pages[anchor!.page]!.floats ?? [];
		const picture = floats[0]!;
		expect(anchor!.y + page.marginTopPx).toBeGreaterThanOrEqual(picture.yPx + picture.heightPx - 1);
		expect(firstLineTop(result, 'after')!.page).toBe(anchor!.page);
	});
});
