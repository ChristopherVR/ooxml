import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutBlock, LayoutFloat, LayoutTable } from './input';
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
const table: LayoutTable = {
	kind: 'table',
	id: 't',
	widthPx: 600,
	rows: [
		{
			cells: [
				{ paragraphs: [{ kind: 'paragraph', id: 'c', runs: [{ text: 'cell' }] }], widthPx: 600 },
			],
		},
	],
};
// A logo on the right half, from 50 to 150 px down the page; its tight wrap polygon ends at 80 %.
const logo = (wrap: string): LayoutFloat => ({
	partName: 'word/media/a.png',
	contentType: 'image/png',
	widthPx: 300,
	heightPx: 100,
	relativeFromH: 'margin',
	offsetXPx: 300,
	relativeFromV: 'page',
	offsetYPx: 50,
	wrap,
	wrapText: 'bothSides',
	wrapSidesPx: { left: 0, right: 0 },
	...(wrap === 'tight'
		? {
				wrapPolygon: {
					vertices: [
						{ x: 0, y: 0 },
						{ x: 0, y: 0.8 },
						{ x: 1, y: 0.8 },
						{ x: 1, y: 0 },
					],
					leftPx: 0,
					rightPx: 0,
				},
			}
		: {}),
});
const tableTop = (wrap: string) => {
	const blocks: LayoutBlock[] = [
		{ kind: 'paragraph', id: 'p', runs: [{ text: 'a' }], floats: [logo(wrap)] },
		table,
	];
	const { pages } = layoutDocument({ sections: [{ page, blocks }] }, measurer);
	return pages[0]!.columns[0]!.blocks.find((block) => block.blockId === 't')!.yPx;
};

describe('an in-flow table under a wrapped picture', () => {
	// 3266: the header logo (wrapTight) reaches 17 pt into the body; Word starts the full-width
	// table under it instead of over it.
	it('starts below the authored wrap polygon of a tight picture', () => {
		expect(tableTop('tight')).toBeCloseTo(30);
	});
	it('starts below a square picture', () => {
		expect(tableTop('square')).toBeCloseTo(50);
	});
});
