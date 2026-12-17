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

// A figure row with text above and below its picture: reduced-height balancing must never cut it,
// or the cut would copy the picture into both fragments or leave it hanging below the first.
const textLines = (id: string, count: number): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: Array.from({ length: count }, (_, i) => `${id}-${i}`).join('\n') }],
});
const figureRow: LayoutTable = {
	...figure,
	id: 'figure-row',
	rows: [
		{
			cells: [
				{
					widthPx: 190,
					paragraphs: [
						textLines('above', 3),
						// The picture's own paragraph runs six lines below it.
						{ ...figure.rows[0]!.cells[0]!.paragraphs[0]!, ...textLines('picture', 6) },
						textLines('below', 3),
					],
				},
			],
		},
	],
};

function figureBand(blocks: LayoutSection['blocks'], columns = 2) {
	const sections: LayoutSection[] = [
		{ page, columns: { count: columns, gapPx: 10 }, blocks },
		{ page, break: 'continuous', blocks: [paragraph('after')] },
	];
	const { pages } = layoutSections({ sections }, measurer);
	const placed = pages.flatMap((result) =>
		result.columns.flatMap((column, columnIndex) =>
			column.blocks.flatMap((block) =>
				block.kind === 'table' && block.blockId === 'figure-row'
					? block.rows.flatMap((row) =>
							row.cells.flatMap((cell) =>
								cell.flatMap((box) =>
									(box.floats ?? []).map((float) => ({
										page: result.index,
										columnIndex,
										rowTop: block.yPx + row.yPx,
										rowBottom: block.yPx + row.yPx + row.heightPx,
										top: block.yPx + row.yPx + box.yPx + float.yPx,
										float,
									})),
								),
							),
						)
					: [],
			),
		),
	);
	return { pages, placed };
}

it('keeps a figure row whole when balancing would cut through its picture', () => {
	// In one column the row (3 lines, an 80 px picture above 6 lines, 3 lines) is not cut.
	const reference = figureBand([figureRow], 1).placed;
	const { pages, placed } = figureBand([figureRow, textLines('tail', 4)]);
	expect(pages).toHaveLength(1);
	// The picture is laid out exactly once, at the same place in its row, and inside the row.
	expect(placed).toHaveLength(1);
	const [only] = placed;
	expect(only!.float).toMatchObject({ widthPx: 100, heightPx: 80 });
	expect(only!.float).toEqual(reference[0]!.float);
	expect(only!.top - only!.rowTop).toBeCloseTo(reference[0]!.top - reference[0]!.rowTop);
	expect(only!.top).toBeGreaterThanOrEqual(only!.rowTop - 1e-6);
	expect(only!.top + only!.float.heightPx).toBeLessThanOrEqual(only!.rowBottom + 1e-6);
});
