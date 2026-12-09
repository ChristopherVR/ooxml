import { expect, it } from 'vitest';
import { twips } from '../index';
import type { TextMeasurer } from './measure';
import { layoutSections } from './page-flow';
import type { LayoutPageGeometry, LayoutParagraph, LayoutTable } from './input';
import type { LayoutTableBox } from './result';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 8, lineHeightOf: () => 20 };
const page: LayoutPageGeometry = {
	widthPx: 600,
	heightPx: 1000,
	marginTopPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
	marginRightPx: 0,
};

// A one-cell table whose paragraph (`beforePx` before) holds a square picture 100 px high that leaves
// no room beside it, at the paragraph's top.
const table = (beforePx: number): LayoutTable => {
	const holder: LayoutParagraph = {
		kind: 'paragraph',
		id: 'holder',
		spacingBeforeTwips: twips(beforePx * 15),
		runs: [{ text: 'Texte' }],
		floats: [
			{
				partName: 'word/media/a.png',
				contentType: 'image/png',
				widthPx: 200,
				heightPx: 100,
				wrap: 'square',
				wrapText: 'bothSides',
				relativeFromH: 'column',
				relativeFromV: 'paragraph',
				offsetXPx: 0,
				offsetYPx: 0,
			},
		],
	};
	return {
		kind: 'table',
		id: 'cell',
		widthPx: 200,
		rows: [{ cells: [{ widthPx: 200, paragraphs: [holder] }] }],
	};
};

// R-cote-etroit D, G4, T30 (Word 16): in a cell, a picture is placed from its paragraph's top,
// before the space before, and a first line pushed below it keeps that space above it (rows
// 104.2 pt, not 98.2, with 6 pt before) as below a floating table (R-avant-sous-flottant).
it('keeps the space before above a first line pushed below its own picture in a cell', () => {
	const { pages } = layoutSections({ sections: [{ page, blocks: [table(8)] }] }, measurer);
	const box = pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	const holder = box.rows[0]!.cells[0]![0]!;
	if (holder.kind !== 'paragraph') throw new Error('holder');
	expect(holder.lines[0]!.yPx).toBeCloseTo(100);
	expect(box.rows[0]!.heightPx).toBeCloseTo(128);
});
