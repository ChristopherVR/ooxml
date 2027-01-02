import { describe, expect, it } from 'vitest';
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

/**
 * A one-cell table whose paragraph holds a square-wrapped picture 100 px high, with `sidePx` of
 * room on each side of it (the picture's 12 px wrap distance included).
 */
const cell = (sidePx: number, text: string): LayoutTable => {
	const widthPx = 146 + 2 * sidePx;
	const holder: LayoutParagraph = {
		kind: 'paragraph',
		id: 'holder',
		runs: [{ text }],
		floats: [
			{
				partName: 'word/media/a.png',
				contentType: 'image/png',
				widthPx: 146 - 2 * 12,
				heightPx: 100,
				wrap: 'square',
				wrapText: 'bothSides',
				wrapSidesPx: { left: 12, right: 12 },
				relativeFromH: 'column',
				relativeFromV: 'paragraph',
				offsetXPx: sidePx + 12,
				offsetYPx: 0,
			},
		],
	};
	return {
		kind: 'table',
		id: 'cell',
		widthPx,
		rows: [{ cells: [{ widthPx, paragraphs: [holder] }] }],
	};
};

const rowHeight = (sidePx: number, text: string) => {
	const { pages } = layoutSections(
		{ sections: [{ page, blocks: [cell(sidePx, text)] }] },
		measurer,
	);
	const table = pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	return table.rows[0]!.heightPx;
};

// M-51: the header's third cell is an empty paragraph holding a square picture with 19 pt on each
// side. Word keeps the paragraph mark beside the picture once a side is 18 pt (24 px) wide, for
// marks of 11, 18 and 36 pt alike (R-cote-etroit-2), so the row only reaches the picture's
// bottom; a line of text goes there too, unless its first word has no room.
describe('an empty paragraph beside a picture with narrow sides', () => {
	it('keeps its mark beside the picture once a side is 18 pt wide', () => {
		expect(rowHeight(25, '')).toBe(100);
		expect(rowHeight(24, '')).toBe(100);
	});

	it('moves the mark below the picture when both sides are narrower', () => {
		expect(rowHeight(22, '')).toBe(120);
	});

	it('keeps a word beside the picture where it fits, and moves a longer one below', () => {
		expect(rowHeight(25, 'x')).toBe(100);
		expect(rowHeight(22, 'x')).toBe(120);
		expect(rowHeight(25, 'xxxx')).toBe(120);
	});
});
