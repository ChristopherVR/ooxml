import { expect, it } from 'vitest';
import type { TextMeasurer } from './measure';
import { layoutSections } from './page-flow';
import type { LayoutPageGeometry, LayoutParagraph, LayoutSection, LayoutTable } from './input';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const page: LayoutPageGeometry = {
	widthPx: 400,
	heightPx: 1000,
	marginTopPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
	marginRightPx: 0,
};
const paragraph = (id: string): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: 'several words that wrap over a few lines in a narrow column' }],
});
// A figure table: its picture floats top and bottom in its cell, which only makes the row taller.
const figure: LayoutTable = {
	kind: 'table',
	id: 'figure',
	widthPx: 190,
	rows: [
		{
			cells: [
				{
					widthPx: 190,
					paragraphs: [
						{
							kind: 'paragraph',
							id: 'picture',
							runs: [{ text: '' }],
							floats: [
								{
									partName: 'word/media/a.png',
									contentType: 'image/png',
									widthPx: 100,
									heightPx: 80,
									wrap: 'topAndBottom',
									relativeFromH: 'column',
									relativeFromV: 'paragraph',
									offsetXPx: 20,
									offsetYPx: 0,
								},
							],
						},
					],
				},
			],
		},
	],
};

// M-112: a continuous two-column section holding a figure table is balanced like any other, and
// the next continuous section starts under it on the same page.
it('balances a column band whose table holds a picture laid out in its cell', () => {
	const sections: LayoutSection[] = [
		{
			page,
			columns: { count: 2, gapPx: 10 },
			blocks: [paragraph('p0'), paragraph('p1'), figure, paragraph('p2'), paragraph('p3')],
		},
		{ page, break: 'continuous', blocks: [paragraph('after')] },
	];
	const { pages } = layoutSections({ sections }, measurer);
	expect(pages).toHaveLength(1);
	const columns = pages[0]!.columns;
	const bottom = (index: number) =>
		Math.max(...columns[index]!.blocks.map((block) => block.yPx + block.heightPx));
	expect(columns[1]!.blocks.length).toBeGreaterThan(0);
	const after = columns.flatMap((column) => column.blocks).find((b) => b.blockId === 'after')!;
	// Unbalanced, the band would fill the first column and push the next section to page 2.
	expect(after.yPx).toBeCloseTo(Math.max(bottom(0), bottom(1)));
	expect(after.yPx).toBeLessThan(200);
});
