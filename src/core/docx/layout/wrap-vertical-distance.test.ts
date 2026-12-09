import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutFloat } from './input';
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
// 3316: a logo positioned from the top margin, top-and-bottom wrapped, with distB 457200 EMU.
const logo = (bottom: number, wrap = 'topAndBottom'): LayoutFloat => ({
	partName: 'word/media/a.png',
	contentType: 'image/png',
	widthPx: 600,
	heightPx: 60,
	relativeFromH: 'margin',
	offsetXPx: 0,
	relativeFromV: 'topMargin',
	offsetYPx: 60,
	wrap,
	...(bottom ? { wrapVerticalPx: { top: 0, bottom } } : {}),
});
const titleTop = (float: LayoutFloat, anchorText = '') => {
	const { pages } = layoutDocument(
		{
			sections: [
				{
					page,
					blocks: [
						{ kind: 'paragraph', id: 'logo', runs: [{ text: anchorText }], floats: [float] },
						{ kind: 'paragraph', id: 'title', runs: [{ text: 'Title' }] },
					],
				},
			],
		},
		measurer,
	);
	const sheet = pages[0]!;
	const title = sheet.columns[0]!.blocks.find((block) => block.blockId === 'title')!;
	return sheet.marginTopPx + title.yPx;
};

describe('the space a wrapped picture keeps above and below it (distT/distB)', () => {
	// Word sets 3316's title 36 pt (48 px) under the logo: text clears the picture plus its distB.
	it.each(['topAndBottom', 'square'])('pushes the text under a %s picture by its distB', (wrap) => {
		const without = titleTop(logo(0, wrap));
		expect(titleTop(logo(48, wrap)) - without).toBeCloseTo(48, 6);
	});

	// A wrapped text box keeps its distT/distB only from empty paragraph marks: Word sets lines of
	// text against the box itself (issue-809 chart text boxes, export-pdf-anchor-chart.test.ts).
	it('sets lines of text under a square text box at its edge', () => {
		const box = (bottom: number): LayoutFloat => ({
			...logo(bottom, 'square'),
			textBox: { blocks: [] },
		});
		expect(titleTop(box(48), 'Anchor')).toBeCloseTo(titleTop(box(0), 'Anchor'), 6);
	});
});
