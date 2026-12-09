import { describe, expect, it } from 'vitest';
import { twips } from '../index';
import { layoutSections } from './page-flow';
import type {
	LayoutDocumentInput,
	LayoutPageGeometry,
	LayoutParagraph,
	LayoutTable,
} from './input';
import type { TextMeasurer } from './measure';
import { cellVerticalOffset } from './result';
import { at } from './test-helpers';

// 10px/char, 20px lines: a 100px-tall, 0-margin page holds exactly 5 lines.
const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: () => 20,
};
const geometry = (widthPx: number, heightPx: number): LayoutPageGeometry => ({
	widthPx,
	heightPx,
	marginTopPx: 0,
	marginRightPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
});
function para(id: string, lines: number, extra: Partial<LayoutParagraph> = {}): LayoutParagraph {
	return {
		kind: 'paragraph',
		id,
		runs: [{ text: Array.from({ length: lines }, (_, i) => `L${i}`).join('\n') }],
		...extra,
	};
}
function linesOf(pageIndex: number, result: ReturnType<typeof layoutSections>) {
	return at(at(result.pages, pageIndex).columns, 0).blocks.flatMap((b) =>
		b.kind === 'paragraph' ? b.lines.length : 0,
	);
}

describe('layoutSections: page geometry per section', () => {
	it('uses each section’s own page size', () => {
		const input: LayoutDocumentInput = {
			sections: [
				{ page: geometry(200, 100), blocks: [para('p1', 1)] },
				{ page: geometry(300, 150), blocks: [para('p2', 1)] },
			],
		};
		const result = layoutSections(input, measurer);
		expect(result.pages).toHaveLength(2);
		expect(result.pages[0]).toMatchObject({ widthPx: 200, heightPx: 100 });
		expect(result.pages[1]).toMatchObject({ widthPx: 300, heightPx: 150 });
	});
});

describe('layoutSections: explicit page breaks', () => {
	it('starts a fresh page at an explicit page-break run', () => {
		const input: LayoutDocumentInput = {
			sections: [
				{
					page: geometry(200, 100),
					blocks: [
						{
							kind: 'paragraph',
							id: 'p1',
							runs: [{ text: 'before', breakAfter: 'page' }, { text: 'after' }],
						},
					],
				},
			],
		};
		const result = layoutSections(input, measurer);
		expect(result.pages).toHaveLength(2);
		expect(at(at(result.pages, 0).columns, 0).blocks).toHaveLength(1);
		expect(at(at(result.pages, 1).columns, 0).blocks).toHaveLength(1);
	});
});

describe('layoutSections: widow/orphan control', () => {
	it('pulls a line back so the next page never starts with a single stranded line (widow)', () => {
		const input: LayoutDocumentInput = {
			sections: [{ page: geometry(200, 100), blocks: [para('p1', 6)] }],
		};
		const result = layoutSections(input, measurer);
		expect(result.pages).toHaveLength(2);
		expect(linesOf(0, result)).toEqual([4]);
		expect(linesOf(1, result)).toEqual([2]);
	});

	it('moves a three-line paragraph when the only possible split would strand a line', () => {
		const result = layoutSections(
			{ sections: [{ page: geometry(200, 100), blocks: [para('filler', 3), para('target', 3)] }] },
			measurer,
		);
		expect(linesOf(0, result)).toEqual([3]);
		expect(linesOf(1, result)).toEqual([3]);
	});

	it('never leaves a single line alone at the bottom of a page (orphan)', () => {
		const filler = para('filler', 4); // consumes 80px of the 100px page, leaving one line's worth
		const target = para('target', 3);
		const input: LayoutDocumentInput = {
			sections: [{ page: geometry(200, 100), blocks: [filler, target] }],
		};
		const result = layoutSections(input, measurer);
		expect(result.pages).toHaveLength(2);
		expect(linesOf(0, result)).toEqual([4]);
		expect(linesOf(1, result)).toEqual([3]);
	});
});

describe('layoutSections: keepNext and keepLines', () => {
	it('keeps a keepNext paragraph together with the block that follows it', () => {
		const filler = para('filler', 4); // leaves 20px (1 line) of room
		const keeper = para('keeper', 1, { keepNext: true });
		const follower = para('follower', 2);
		const input: LayoutDocumentInput = {
			sections: [{ page: geometry(200, 100), blocks: [filler, keeper, follower] }],
		};
		const result = layoutSections(input, measurer);
		// keeper alone would fit the remaining 20px, but since it must stay with
		// follower (3 lines together), the whole pair moves to the next page.
		expect(result.pages).toHaveLength(2);
		expect(linesOf(0, result)).toEqual([4]);
		expect(linesOf(1, result)).toEqual([1, 2]);
	});

	it('never splits a keepLines paragraph across pages when it fits a fresh page', () => {
		const filler = para('filler', 4); // leaves 20px of room
		const target = para('target', 3, { keepLines: true });
		const input: LayoutDocumentInput = {
			sections: [{ page: geometry(200, 100), blocks: [filler, target] }],
		};
		const result = layoutSections(input, measurer);
		expect(result.pages).toHaveLength(2);
		expect(linesOf(0, result)).toEqual([4]);
		expect(linesOf(1, result)).toEqual([3]);
	});
});

describe('layoutSections: table row fragmentation', () => {
	function table(rows: number, options: { cantSplitRow?: number } = {}): LayoutTable {
		return {
			kind: 'table',
			id: 't1',
			rows: [
				{ isHeader: true, cells: [{ paragraphs: [para('h', 1)] }] },
				...Array.from({ length: rows }, (_, i) => ({
					cells: [{ paragraphs: [para(`r${i}`, 1)] }],
					cantSplit: options.cantSplitRow === i,
				})),
			],
		};
	}

	it('repeats the header row at the top of every page the table continues onto', () => {
		// Header (20px) + 4 data rows (20px each) = 100px on page 1 exactly; the
		// remaining rows must continue onto page 2 with the header repeated.
		const input: LayoutDocumentInput = {
			sections: [{ page: geometry(200, 100), blocks: [table(6)] }],
		};
		const result = layoutSections(input, measurer);
		expect(result.pages.length).toBeGreaterThanOrEqual(2);
		const page1 = at(at(at(result.pages, 0).columns, 0).blocks, 0);
		const page2 = at(at(at(result.pages, 1).columns, 0).blocks, 0);
		expect(page1.kind).toBe('table');
		expect(page2.kind).toBe('table');
		if (page1.kind === 'table' && page2.kind === 'table') {
			expect(at(page1.rows, 0).repeated).toBe(false);
			expect(at(page2.rows, 0).repeated).toBe(true);
		}
	});

	it('draws the header row once when it moves to the top of the next page (#324)', () => {
		const filler = para('filler', 4); // leaves 20px, too little for the two-line header
		const table: LayoutTable = {
			kind: 'table',
			id: 't324',
			rows: [
				{ isHeader: true, cells: [{ paragraphs: [para('h', 2)] }] },
				{ cells: [{ paragraphs: [para('r0', 1)] }] },
				{ cells: [{ paragraphs: [para('r1', 1)] }] },
			],
		};
		const result = layoutSections(
			{ sections: [{ page: geometry(200, 100), blocks: [filler, table] }] },
			measurer,
		);
		const boxes = result.pages.flatMap((page) =>
			at(page.columns, 0).blocks.filter((block) => block.kind === 'table'),
		);
		expect(boxes).toHaveLength(1);
		const box = at(boxes, 0);
		if (box.kind !== 'table') throw new Error('table expected');
		expect(box.rows.map((row) => row.repeated)).toEqual([false, false, false]);
		expect(box.rows.map((row) => at(at(row.cells, 0), 0).blockId)).toEqual(['h', 'r0', 'r1']);
	});

	it('moves a cantSplit row whole to the next page instead of splitting it', () => {
		const tall: LayoutTable = {
			kind: 'table',
			id: 't2',
			rows: [
				{ cells: [{ paragraphs: [para('r0', 4)] }] }, // fills the 100px page
				{ cells: [{ paragraphs: [para('r1', 2)] }], cantSplit: true },
			],
		};
		const input: LayoutDocumentInput = { sections: [{ page: geometry(200, 100), blocks: [tall] }] };
		const result = layoutSections(input, measurer);
		expect(result.pages).toHaveLength(2);
		const page2 = at(at(at(result.pages, 1).columns, 0).blocks, 0);
		expect(page2.kind).toBe('table');
		if (page2.kind === 'table') {
			expect(page2.rows).toHaveLength(1);
			expect(at(at(at(page2.rows, 0).cells, 0), 0).lines).toHaveLength(2); // whole row, not split
		}
	});

	it('sets the rest of a split row at the top of its centred and bottom cells', () => {
		// Word 16 (modes 11 to 15): the cells of a split row keep their alignment on the first page
		// and start at the top on the next, whatever their alignment.
		for (const verticalAlign of ['center', 'bottom'] as const) {
			const split: LayoutTable = {
				kind: 'table',
				id: 'tsplit',
				rows: [
					{
						cells: [
							{ paragraphs: [para('short', 7)], verticalAlign },
							{ paragraphs: [para('long', 9)], verticalAlign },
						],
					},
				],
			};
			const result = layoutSections(
				{ sections: [{ page: geometry(200, 100), blocks: [split] }] },
				measurer,
			);
			const page2 = at(at(at(result.pages, 1).columns, 0).blocks, 0);
			if (page2.kind !== 'table') throw new Error('table expected');
			const row = at(page2.rows, 0);
			expect(row.cells.map((cell) => at(cell, 0).lines.length)).toEqual([2, 4]);
			expect(row.geometry?.map((cell) => cellVerticalOffset(cell, row.heightPx))).toEqual([0, 0]);
		}
	});

	it('moves a row whole when one of its cells keeps no line on the page', () => {
		// Word 16: beside a cell whose one line needs its space after below it, a cell with a line that
		// fits alone does not stay behind; the row starts on the next page.
		const split: LayoutTable = {
			kind: 'table',
			id: 'tmove',
			rows: [
				{
					cells: [
						{ paragraphs: [para('number', 1)] },
						{ paragraphs: [para('name', 1, { spacingAfterTwips: twips(300) })] },
					],
				},
			],
		};
		const result = layoutSections(
			{ sections: [{ page: geometry(200, 100), blocks: [para('filler', 4), split] }] },
			measurer,
		);
		const tables = result.pages.map(
			(page) => at(page.columns, 0).blocks.filter((block) => block.kind === 'table').length,
		);
		expect(tables).toEqual([0, 1]);
	});
});

describe('layoutSections: odd/even section breaks and vertical alignment', () => {
	it('leaves a blank page so an odd-page section starts on an odd page', () => {
		const result = layoutSections(
			{
				sections: [
					{ page: geometry(200, 100), blocks: [para('p1', 1)] },
					{ page: geometry(300, 200), blocks: [para('p2', 1)], break: 'oddPage' },
				],
			},
			measurer,
		);
		expect(result.pages).toHaveLength(3);
		expect(at(at(result.pages, 1).columns, 0).blocks).toHaveLength(0);
		expect(result.pages[1]).toMatchObject({
			sectionIndex: 0,
			pageInSection: 1,
			widthPx: 300,
			heightPx: 200,
		});
		expect(result.pages[2]).toMatchObject({ index: 2, sectionIndex: 1, pageInSection: 0 });
	});

	it('does not add a blank page when the even-page section already lands on an even page', () => {
		const result = layoutSections(
			{
				sections: [
					{ page: geometry(200, 100), blocks: [para('p1', 1)] },
					{ page: geometry(200, 100), blocks: [para('p2', 1)], break: 'evenPage' },
				],
			},
			measurer,
		);
		expect(result.pages).toHaveLength(2);
	});

	it('centers and bottom-aligns content on the page', () => {
		const layout = (verticalAlign: 'center' | 'bottom') =>
			at(
				at(
					at(
						layoutSections(
							{ sections: [{ page: geometry(200, 100), blocks: [para('p1', 1)], verticalAlign }] },
							measurer,
						).pages,
						0,
					).columns,
					0,
				).blocks,
				0,
			).yPx;
		expect(layout('center')).toBe(40);
		expect(layout('bottom')).toBe(80);
	});

	describe('with a picture placed on the page behind the text (3316)', () => {
		const picture = (heightPx: number, relativeFromV = 'page') => ({
			partName: '/word/media/fond.png',
			contentType: 'image/png',
			widthPx: 200,
			heightPx,
			relativeFromV,
			offsetYPx: 0,
			behindText: true,
			wrap: 'none',
		});
		const tops = (
			heightPx: number,
			{ relativeFromV = 'page', verticalAlign = 'center' as 'center' | 'bottom', lines = 1 } = {},
		) =>
			layoutSections(
				{
					sections: [
						{
							page: { ...geometry(200, 120), marginTopPx: 10, marginBottomPx: 10 },
							verticalAlign,
							blocks: [para('p1', lines, { floats: [picture(heightPx, relativeFromV)] })],
						},
					],
				},
				measurer,
			).pages.map((page) => at(at(page.columns, 0).blocks, 0).yPx);

		it('centres the text below it', () => {
			// Word probe: a background picture anchored at a set offset from the page counts in the
			// centred content; reaching the bottom margin, it leaves the text at the top.
			// 100 px of text area, one 20 px line: centred at 40 without the picture.
			expect(tops(5)).toEqual([40]);
			// Picture bottom 70 px from the page top = 60 px into the text area: (100 - 60) / 2.
			expect(tops(70)).toEqual([20]);
			expect(tops(120)).toEqual([0]);
			// Positioned from the paragraph, it moves with the text and does not count.
			expect(tops(70, { relativeFromV: 'paragraph' })).toEqual([40]);
		});

		it('changes nothing when the picture ends above the text bottom', () => {
			// Bottom 25 px from the page top: 15 px into the text area, above the line's 20 px.
			expect(tops(25)).toEqual([40]);
		});

		it("counts it only on the page holding its paragraph's first fragment", () => {
			// Seven lines: five fill page 1, two (40 px) are centred on page 2 as without a picture.
			expect(tops(70, { lines: 7 })).toEqual([0, 30]);
		});

		it('leaves bottom-aligned text at the bottom margin (no Word evidence for pictures there)', () => {
			expect(tops(70, { verticalAlign: 'bottom' })).toEqual([80]);
		});
	});
});

describe('layoutSections: page bottom', () => {
	it('moves a line that does not fit to the next page instead of overflowing the margin', () => {
		// The 100px page holds five 20px lines; the five-line filler leaves no room.
		const input: LayoutDocumentInput = {
			sections: [{ page: geometry(200, 100), blocks: [para('filler', 5), para('next', 1)] }],
		};
		const result = layoutSections(input, measurer);
		expect(result.pages).toHaveLength(2);
		expect(at(at(at(result.pages, 1).columns, 0).blocks, 0).blockId).toBe('next');
	});
});
