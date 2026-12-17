import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutParagraph, LayoutTable } from './input';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, text: string, keepNext = false): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text }],
	...(keepNext ? { keepNext: true } : {}),
});
/** One row whose first cell holds three paragraphs, `kept` of them with keepNext. */
const table = (kept: number): LayoutTable => ({
	kind: 'table',
	id: 't',
	widthPx: 600,
	rows: [
		{
			cells: [
				{
					widthPx: 300,
					paragraphs: [0, 1, 2].map((index) =>
						paragraph(`c${index}`, `cell ${index}`, index === kept),
					),
				},
				{ widthPx: 300, paragraphs: [paragraph('d', 'other cell')] },
			],
		},
	],
});
const pageOf = (pages: ReturnType<typeof layoutDocument>['pages'], id: string) =>
	pages.findIndex((laid) =>
		laid.columns.some((column) => column.blocks.some((block) => block.blockId === id)),
	);

// R-rangee-garder (Word 16, modes 14 and 15): a one-row table ends 20 px above the bottom margin
// and the two-line paragraph after it does not fit. Word moves the row on with that paragraph only
// when the first paragraph of its first cell has keepNext (M-130 t35, by its heading style); the
// same property on the middle or last paragraph leaves the row on its page.
describe('a table row kept with the next block', () => {
	const pagesFor = (kept: number) => {
		const filler = Array.from({ length: 36 }, (_, index) => paragraph(`f${index}`, 'line'));
		return layoutDocument(
			{
				sections: [
					{ page, blocks: [...filler, table(kept), paragraph('after', 'after\nsecond line')] },
				],
			},
			measurer,
		).pages;
	};

	it('moves on with it when its first paragraph has keepNext', () => {
		const pages = pagesFor(0);
		expect(pageOf(pages, 't')).toBe(1);
		expect(pageOf(pages, 'after')).toBe(1);
	});

	it.each([1, 2])('stays on its page when paragraph %d has keepNext', (kept) => {
		const pages = pagesFor(kept);
		expect(pageOf(pages, 't')).toBe(0);
		expect(pageOf(pages, 'after')).toBe(1);
	});
});
