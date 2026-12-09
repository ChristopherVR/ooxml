import { describe, expect, it } from 'vitest';
import { twips } from '../index';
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
const paragraph = (id: string, before = 0): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	spacingBeforeTwips: twips(before),
	runs: [{ text: id }],
});
// A full-width floating table at its anchor paragraph's top (w:tblpY 0), two rows of one line.
const table: LayoutTable = {
	kind: 'table',
	id: 't',
	widthPx: 600,
	floating: {
		relativeFromH: 'margin',
		alignH: 'center',
		offsetXPx: 0,
		relativeFromV: 'paragraph',
		offsetYPx: 0,
		distance: { topPx: 0, rightPx: 10, bottomPx: 0, leftPx: 10 },
	},
	rows: [0, 1].map((index) => ({
		cells: [{ paragraphs: [paragraph(`c${index}`)], widthPx: 600 }],
	})),
};

describe('a paragraph pushed below its floating table', () => {
	// R-avant-sous-flottant T5/T6: Word starts the table at the paragraph's top and sets the first
	// line below the table after the paragraph's 10 or 20 pt space before.
	it('keeps its space before above its first line', () => {
		const { pages } = layoutDocument(
			{ sections: [{ page, blocks: [paragraph('before'), table, paragraph('anchor', 300)] }] },
			measurer,
		);
		const blocks = pages[0]!.columns[0]!.blocks;
		const frame = blocks.find((block) => block.blockId === 't')!;
		const anchor = blocks.find((block) => block.blockId === 'anchor');
		if (anchor?.kind !== 'paragraph') throw new Error('anchor');
		expect(frame.yPx).toBeCloseTo(20);
		expect(anchor.yPx + anchor.lines[0]!.yPx).toBeCloseTo(frame.yPx + frame.heightPx + 20);
	});
});
