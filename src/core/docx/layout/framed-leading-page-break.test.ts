import { describe, expect, it } from 'vitest';
import { createFakeMeasurer, layoutSections } from './index';
import type { LayoutParagraph, LayoutTable } from './input';
import type { LayoutParagraphBox } from './result';
import { NO_TWIPS, pxToTwips } from './units';

const measurer = createFakeMeasurer();
// 400 px of body, 20 px lines.
const PAGE = {
	widthPx: 500,
	heightPx: 500,
	marginTopPx: 50,
	marginBottomPx: 50,
	marginLeftPx: 50,
	marginRightPx: 50,
};
const border = { widthPx: 1, style: 'solid', color: '000000', spacePx: 2 } as const;
const marker = { text: '', fontSizePt: 12, breakAfter: 'page' } as const;
const framed = (): LayoutParagraph => ({
	kind: 'paragraph',
	id: 'framed',
	lineSpacingTwips: pxToTwips(20),
	lineSpacingRule: 'exact',
	spacingBeforeTwips: NO_TWIPS,
	spacingAfterTwips: NO_TWIPS,
	borders: { top: border },
	runs: [marker, { text: 'Text', fontSizePt: 12 }],
});
const table = (heightPx: number): LayoutTable => ({
	kind: 'table',
	id: 'table',
	rows: [
		{
			heightPx,
			heightRule: 'exact',
			cells: [{ paragraphs: [{ kind: 'paragraph', id: 'row', runs: [{ text: 'A' }] }] }],
		},
	],
});
const boxes = (heightPx: number) =>
	layoutSections(
		{ sections: [{ page: PAGE, blocks: [table(heightPx), framed()] }] },
		measurer,
	).pages.map((page) =>
		page.columns.flatMap((column) =>
			column.blocks.filter((block): block is LayoutParagraphBox => block.blockId === 'framed'),
		),
	);

describe('a bordered paragraph that opens with a page break (R-saut-bordure)', () => {
	it('consumes the break at the page foot without a blank page (M-144)', () => {
		// 10 px left: the empty marker line does not fit.
		const pages = boxes(390);
		expect(pages).toHaveLength(2);
		expect(pages[1]![0]!.lines.length).toBe(1);
	});

	it('draws its border with the text on the next page, not under the break', () => {
		for (const heightPx of [390, 300]) {
			const [first, second] = boxes(heightPx);
			expect(first!.every((box) => !box.frame)).toBe(true);
			const text = second![0]!;
			expect(text.frame?.borders?.top).toBeDefined();
			// The text sits below the border and its space, as at the top of a bordered paragraph.
			expect(text.lines[0]!.yPx).toBeGreaterThan(0);
		}
	});
});
