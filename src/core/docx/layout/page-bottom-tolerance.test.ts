import { describe, expect, it } from 'vitest';
import { layoutSections } from './page-flow';
import type { LayoutBlock, LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';
import { twipsToPx } from './units';
import { twips } from '../index';

// A 100px body under lines of 20px + `excess` / 5: five lines end `excess` px past its bottom.
const linesOf = (id: string, count = 5): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: Array.from({ length: count }, (_, i) => `L${i}`).join('\n') }],
});
const layoutOf = (excess: number, block: LayoutBlock) => {
	const measurer: TextMeasurer = {
		widthOf: (text) => text.length * 10,
		lineHeightOf: () => 20 + excess / 5,
	};
	const page = {
		widthPx: 200,
		heightPx: 100,
		marginTopPx: 0,
		marginRightPx: 0,
		marginBottomPx: 0,
		marginLeftPx: 0,
	};
	return layoutSections({ sections: [{ page, blocks: [block] }] }, measurer).pages;
};
const pagesOf = (excess: number, block: LayoutBlock) => layoutOf(excess, block).length;
// Lines of the cell paragraph that the first page of a split row keeps.
const keptCellLines = (excess: number) => {
	const table = layoutOf(excess, cell(6))[0]!.columns[0]!.blocks[0] as LayoutTableBox;
	return table.rows[0]!.cells[0]!.reduce((sum, box) => sum + (box.lines?.length ?? 0), 0);
};
const cell = (count = 5): LayoutBlock => ({
	kind: 'table',
	id: 't',
	rows: [{ isHeader: false, cells: [{ paragraphs: [linesOf('c', count)] }] }],
});
const oneTwip = twipsToPx(twips(1));

describe('the last line at the bottom of the body', () => {
	// M-100 p. 1 (Word keeps it): the last cell line ends 0.0006 pt past the bottom with the
	// browser's measured metrics (a summed rounding of the font boxes, not an overflow).
	it('stays on the page when it ends a fraction of a twip past the bottom', () => {
		expect(pagesOf(0.001, linesOf('p'))).toBe(1);
		expect(pagesOf(0.001, cell())).toBe(1);
		expect(keptCellLines(0.001)).toBe(5);
	});

	// R-bas-tolerance (Word 16, mode 15): one twip past the bottom sends the line over, in the body
	// as in a cell.
	it('goes to the next page when it ends one twip past the bottom', () => {
		expect(pagesOf(oneTwip, linesOf('p'))).toBe(2);
		expect(pagesOf(oneTwip, cell())).toBe(2);
		expect(keptCellLines(oneTwip)).toBe(4);
	});
});
