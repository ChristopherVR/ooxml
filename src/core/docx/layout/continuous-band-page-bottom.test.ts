import { expect, it } from 'vitest';
import { layoutSections } from './page-flow';
import type { LayoutPageGeometry, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';

// 20px lines on a 100px page without margins: five lines.
const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page: LayoutPageGeometry = {
	widthPx: 400,
	heightPx: 100,
	marginTopPx: 0,
	marginRightPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
};
const para = (id: string, count: number): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: Array.from({ length: count }, (_, i) => `L${i}`).join('\n') }],
});

// Word 16, 01 / M-01: a continuous two-column section with a 2410 tw bottom margin starts on a page
// opened by a section with a 720 tw margin; its columns run down to the first section's footer.
it('fills the shared page down to the bottom of the section that opened it', () => {
	const result = layoutSections(
		{
			sections: [
				{ page, blocks: [para('before', 1)] },
				{ page: { ...page, marginBottomPx: 40 }, break: 'continuous', blocks: [para('after', 6)] },
			],
		},
		measurer,
	);
	const shared = result.pages[0]!.columns.flatMap((column) => column.blocks);
	const after = shared.find((box) => box.blockId === 'after');
	expect(after?.kind === 'paragraph' ? after.lines.length : 0).toBe(4);
	// The next page is the band's own: its margin applies there.
	expect(result.pages[1]).toMatchObject({ marginBottomPx: 40 });
});
