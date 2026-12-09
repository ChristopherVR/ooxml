import { describe, expect, it } from 'vitest';
import { twips } from '../index';
import { layoutSections } from './page-flow';
import type { LayoutParagraph } from './input';
import type { LayoutResult } from './result';

// 200px page, 20px lines; a one-line note takes 20px plus the 12px separator: the body ends at 168px.
const page = {
	widthPx: 200,
	heightPx: 200,
	marginTopPx: 0,
	marginBottomPx: 0,
	marginLeftPx: 0,
	marginRightPx: 0,
};
const measurer = { widthOf: (text: string) => text.length * 10, lineHeightOf: () => 20 };
const reference = (notes: boolean): LayoutParagraph => ({
	kind: 'paragraph',
	id: 'ref',
	runs: notes ? [{ text: 'R' }, { text: '1', footnoteReferenceId: '1' }] : [{ text: 'R' }],
	...(notes
		? {
				footnotes: [
					{
						id: '1',
						paragraphs: [{ kind: 'paragraph' as const, id: 'n1', runs: [{ text: 'N' }] }],
					},
				],
			}
		: {}),
});
const lines = (id: string, count: number): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	widowControl: false,
	runs: [{ text: Array.from({ length: count }, (_, index) => `L${index}`).join('\n') }],
});
// 10px of space after.
const test: LayoutParagraph = {
	kind: 'paragraph',
	id: 'test',
	runs: [{ text: 'T' }],
	spacingAfterTwips: twips(150),
};
const pageOf = (result: LayoutResult, id: string) =>
	result.pages.findIndex((sheet) =>
		sheet.columns.some((column) => column.blocks.some((block) => block.blockId === id)),
	);

describe('space after the last body paragraph above the notes (R-apres-sur-notes)', () => {
	it('must fit above the note separator', () => {
		// The test line ends at 160px; with its space after it reaches 170px, past the 168px limit.
		const result = layoutSections(
			{ sections: [{ page, blocks: [reference(true), lines('body', 6), test] }] },
			measurer,
		);
		expect(pageOf(result, 'test')).toBe(1);
	});

	it('still runs past the bottom margin of a page without notes', () => {
		// Ends at 200px, its space after runs past the page bottom.
		const result = layoutSections(
			{ sections: [{ page, blocks: [reference(false), lines('body', 8), test] }] },
			measurer,
		);
		expect(pageOf(result, 'test')).toBe(0);
	});

	it('moves a keep-with-next paragraph with a follower whose space after cannot fit', () => {
		const heading: LayoutParagraph = { ...lines('heading', 1), keepNext: true };
		const result = layoutSections(
			{ sections: [{ page, blocks: [reference(true), lines('body', 5), heading, test] }] },
			measurer,
		);
		expect(pageOf(result, 'heading')).toBe(1);
		expect(pageOf(result, 'test')).toBe(1);
	});
});
