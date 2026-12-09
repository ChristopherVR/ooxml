import { expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutParagraph, LayoutTable } from './input';
import type { LayoutTableBox } from './result';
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
const paragraph = (id: string, text = ''): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text }],
});
const table: LayoutTable = {
	kind: 'table',
	id: 't',
	widthPx: 600,
	rows: [
		{
			cells: [
				{ widthPx: 300, verticalMerge: 'restart', rowSpan: 2, paragraphs: [paragraph('a', 'a')] },
				{ widthPx: 300, paragraphs: [paragraph('b', 'b')] },
			],
		},
		{
			cells: [
				{
					widthPx: 300,
					verticalMerge: 'continue',
					paragraphs: [paragraph('c1'), paragraph('c2'), paragraph('c3')],
				},
				{ widthPx: 300, paragraphs: [paragraph('d', 'd')] },
			],
		},
	],
};

// M-131: a merge continues into a cell holding a leftover paragraph (11 pt, 8 pt after); Word's
// row is as tall as its other cell, the table 106.9 pt instead of ooxml's 126.4 pt.
it('does not size a row with the cell a vertical merge continues into', () => {
	const { pages } = layoutDocument({ sections: [{ page, blocks: [table] }] }, measurer);
	const box = pages[0]!.columns[0]!.blocks[0] as LayoutTableBox;
	expect(box.rows[1]!.heightPx).toBeCloseTo(20);
});
