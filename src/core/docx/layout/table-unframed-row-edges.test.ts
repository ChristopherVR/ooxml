import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutBlock, LayoutBorder, LayoutTable } from './input';
import type { TextMeasurer } from './measure';
import { twips } from '../index';
import { pxToTwips } from './units';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, text = 'x') => ({
	kind: 'paragraph' as const,
	id,
	runs: [{ text }],
});
const double: LayoutBorder = { style: 'double', widthPx: 3, color: '#000000' };

describe('rows outside the border frame model', () => {
	// M-115, M-100: the label cell has no top rule, its neighbour a double one; Word sets both texts
	// below the row's widest top edge.
	it('set the text of every cell below the widest top edge of the row', () => {
		const table: LayoutTable = {
			kind: 'table',
			id: 't',
			widthPx: 600,
			rows: [
				{
					cells: [
						{ paragraphs: [paragraph('a')], widthPx: 300, borders: { left: double } },
						{ paragraphs: [paragraph('b')], widthPx: 300, borders: { top: double, right: double } },
					],
				},
			],
		};
		const { pages } = layoutDocument({ sections: [{ page, blocks: [table] }] }, measurer);
		const box = pages[0]!.columns[0]!.blocks[0]!;
		if (box.kind !== 'table') throw new Error('table expected');
		const [first, second] = box.rows[0]!.cells;
		expect(first![0]!.yPx).toBeCloseTo(second![0]!.yPx);
		expect(first![0]!.yPx).toBeCloseTo(3);
	});

	// Word 16 (`__fixtures__/table-page-end`): the two lines of a row fit above the bottom margin and
	// its bottom rule does not. The row stays when the rule is the top border of the row below.
	it.each([
		['its own', undefined, 2],
		['from the row below', 0, 1],
	])('count a bottom rule of %s against the page or not', (_, ownBottomPx, count) => {
		const blocks: LayoutBlock[] = [
			...Array.from({ length: 36 }, (_, index) => paragraph(`p${index}`)),
			// 37 lines and 16 px of space after: 756 px.
			{ ...paragraph('p36'), spacingAfterTwips: twips(pxToTwips(16)) },
			{
				kind: 'table',
				id: 't',
				widthPx: 600,
				rows: [
					{
						cells: [
							{
								paragraphs: [paragraph('l1'), paragraph('l2')],
								widthPx: 600,
								borders: { top: double, bottom: double, left: double, right: double },
								...(ownBottomPx === undefined ? {} : { ownBottomPx }),
							},
						],
					},
				],
			},
		];
		const { pages } = layoutDocument({ sections: [{ page, blocks }] }, measurer);
		// 756 px, the row's top rule (3) and its two lines (40): 799 of 800 px; its bottom rule ends at 802.
		expect(pages).toHaveLength(count);
	});
});
