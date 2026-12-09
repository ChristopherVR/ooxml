import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutParagraph, LayoutTable } from './input';
import type { LayoutPageBox } from './result';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
// 800 px of body; the floating table sits 100-180 px down the body, positioned on the page.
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
const rows = (prefix: string, count: number) =>
	Array.from({ length: count }, (_, index) => ({
		cells: [{ paragraphs: [paragraph(`${prefix}${index}`, 'row')], widthPx: 600 }],
	}));
const inFlow = (count: number): LayoutTable => ({
	kind: 'table',
	id: 'form',
	widthPx: 600,
	rows: rows('r', count),
});
const float: LayoutTable = {
	kind: 'table',
	id: 'float',
	widthPx: 600,
	floating: {
		relativeFromH: 'margin',
		offsetXPx: 0,
		relativeFromV: 'page',
		offsetYPx: 200,
		distance: { topPx: 0, rightPx: 10, bottomPx: 0, leftPx: 10 },
	},
	rows: rows('f', 4),
};
const find = (pages: LayoutPageBox[], id: string) =>
	pages.flatMap((sheet, index) =>
		sheet.columns.flatMap((column) =>
			column.blocks.filter((block) => block.blockId === id).map((block) => ({ index, block })),
		),
	);
const layout = (count: number) =>
	layoutDocument(
		{
			sections: [
				{
					page,
					blocks: [paragraph('title', 'title'), inFlow(count), float, paragraph('anchor', '')],
				},
			],
		},
		measurer,
	).pages;

describe('a page-positioned floating table over the in-flow table before it (R-flottant-page-haut)', () => {
	it('pushes that table below itself when the table fits there (K4)', () => {
		const pages = layout(20);
		const [form] = find(pages, 'form');
		const [placed] = find(pages, 'float');
		expect(placed?.index).toBe(0);
		expect(form?.index).toBe(0);
		expect(form!.block.yPx).toBeGreaterThanOrEqual(180 - 1e-6);
	});

	it('moves to the next page when that table cannot fit below it (K10)', () => {
		const pages = layout(35);
		const [form] = find(pages, 'form');
		const [placed] = find(pages, 'float');
		expect(form?.index).toBe(0);
		expect(form!.block.yPx).toBe(20);
		expect(placed?.index).toBe(1);
	});
});
