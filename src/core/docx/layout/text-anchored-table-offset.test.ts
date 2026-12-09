import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutParagraph, LayoutTable } from './input';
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
const paragraph = (id: string, text: string): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text }],
});
// A floating table wider than the text column, anchored 16 px below its paragraph, whose cells
// wrap onto several lines: it is laid out in the text flow.
const table: LayoutTable = {
	kind: 'table',
	id: 't',
	widthPx: 620,
	floating: {
		relativeFromH: 'margin',
		alignH: 'center',
		offsetXPx: 0,
		relativeFromV: 'paragraph',
		offsetYPx: 16,
		distance: { topPx: 0, rightPx: 10, bottomPx: 0, leftPx: 10 },
	},
	rows: Array.from({ length: 2 }, (_, index) => ({
		cells: [
			{
				paragraphs: [paragraph(`c${index}`, 'word '.repeat(30))],
				widthPx: 620,
			},
		],
	})),
};

describe('a text-anchored floating table laid out in the flow', () => {
	// M-115 p. 3: the table and its anchor do not fit under the last line of page 2; Word starts
	// the table at its w:tblpY (238 twips) below the body top of page 3, not at the body top.
	it('keeps its vertical offset on the page it moves to', () => {
		const filler = Array.from({ length: 39 }, (_, index) => paragraph(`f${index}`, 'line'));
		const { pages } = layoutDocument(
			{ sections: [{ page, blocks: [...filler, table, paragraph('after', 'after')] }] },
			measurer,
		);
		expect(pages.length).toBe(2);
		const blocks = pages[1]!.columns[0]!.blocks;
		const fragment = blocks.find((block) => block.blockId === 't')!;
		expect(fragment.yPx).toBeCloseTo(16);
		const after = blocks.find((block) => block.blockId === 'after')!;
		expect(after.yPx).toBeCloseTo(fragment.yPx + fragment.heightPx);
	});
});
