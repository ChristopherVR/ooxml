import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutParagraph, LayoutTable } from './input';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
// 800 px of body: 40 lines of 20 px.
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const lines = (prefix: string, count: number, kept: (index: number) => boolean) =>
	Array.from({ length: count }, (_, index): LayoutParagraph => ({
		kind: 'paragraph',
		id: `${prefix}${index}`,
		runs: [{ text: 'line' }],
		...(kept(index) && { keepNext: true }),
	}));

describe('keep-with-next chains in a row that splits', () => {
	it('moves each chain on in its own cell', () => {
		// The first cell's chain (lines 2 to 32) fits the page; the second cell's (from line 32)
		// runs past it. Cutting the whole row above the second chain put the cut inside the first
		// chain, which then moved the cut to its start: one line of each cell stayed on the page
		// (7f865d6a: a page holding a row's first lines, then a blank one).
		const table: LayoutTable = {
			kind: 'table',
			id: 't',
			widthPx: 600,
			rows: [
				{
					cells: [
						{ paragraphs: lines('a', 60, (index) => index >= 1 && index <= 30), widthPx: 300 },
						{ paragraphs: lines('b', 50, (index) => index >= 31 && index <= 45), widthPx: 300 },
					],
				},
			],
		};
		const { pages } = layoutDocument({ sections: [{ page, blocks: [table] }] }, measurer);
		const first = pages[0]!.columns[0]!.blocks.find((block) => block.blockId === 't');
		const counts =
			first?.kind === 'table'
				? first.rows[0]!.cells.map((cell) => cell.reduce((sum, box) => sum + box.lines.length, 0))
				: [];
		// The first cell fills the page; the second keeps the lines above its chain.
		expect(counts).toEqual([40, 31]);
	});
});
