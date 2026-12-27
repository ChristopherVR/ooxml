import { describe, expect, it } from 'vitest';
import { twips } from '../index';
import type { DocumentModel } from '../model';
import { layoutDocumentModel } from './layout';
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
// Compatibility mode 15 fits the space after above the notes; earlier modes leave the flag off.
const modern = { page, spacingAfterAboveNotes: true as const };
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

describe('space after the last body paragraph above the notes in mode 15 (R-apres-sur-notes)', () => {
	it('must fit above the note separator', () => {
		// The test line ends at 160px; with its space after it reaches 170px, past the 168px limit.
		const result = layoutSections(
			{ sections: [{ ...modern, blocks: [reference(true), lines('body', 6), test] }] },
			measurer,
		);
		expect(pageOf(result, 'test')).toBe(1);
	});

	it('still runs past the bottom margin of a page without notes', () => {
		// Ends at 200px, its space after runs past the page bottom.
		const result = layoutSections(
			{ sections: [{ ...modern, blocks: [reference(false), lines('body', 8), test] }] },
			measurer,
		);
		expect(pageOf(result, 'test')).toBe(0);
	});

	it('moves a keep-with-next paragraph with a follower whose space after cannot fit', () => {
		const heading: LayoutParagraph = { ...lines('heading', 1), keepNext: true };
		const result = layoutSections(
			{ sections: [{ ...modern, blocks: [reference(true), lines('body', 5), heading, test] }] },
			measurer,
		);
		expect(pageOf(result, 'heading')).toBe(1);
		expect(pageOf(result, 'test')).toBe(1);
	});
});

// Word 16.0.20625, 180 documents of 1.08 to 2 lines above notes of 12 to 34 pt.
describe('extra space of multiple line spacing above the notes', () => {
	// The text of the double-spaced line ends at 160px, its extra space at 180px, past 168px.
	const double: LayoutParagraph = {
		kind: 'paragraph',
		id: 'test',
		runs: [{ text: 'T' }],
		lineSpacingTwips: twips(480),
		lineSpacingRule: 'auto',
	};
	const placed = (section: object, notes: boolean, count: number) =>
		pageOf(
			layoutSections(
				{
					sections: [
						{ page, ...section, blocks: [reference(notes), lines('body', count), double] },
					],
				},
				measurer,
			),
			'test',
		);

	it('must fit above them in mode 15, but may run past the bottom margin', () => {
		expect(placed(modern, true, 6)).toBe(1);
		expect(placed(modern, true, 5)).toBe(0);
		expect(placed(modern, false, 8)).toBe(0);
	});

	it('runs into the separator before mode 15', () => {
		expect(placed({}, true, 6)).toBe(0);
	});
});

describe('space after the last body paragraph above the notes before mode 15 (#1095)', () => {
	it('runs into the note separator', () => {
		const result = layoutSections(
			{ sections: [{ page, blocks: [reference(true), lines('body', 6), test] }] },
			measurer,
		);
		expect(pageOf(result, 'test')).toBe(0);
	});

	it('keeps a keep-with-next paragraph whose follower fits without its space after', () => {
		const heading: LayoutParagraph = { ...lines('heading', 1), keepNext: true };
		const result = layoutSections(
			{ sections: [{ page, blocks: [reference(true), lines('body', 5), heading, test] }] },
			measurer,
		);
		expect(pageOf(result, 'heading')).toBe(0);
		expect(pageOf(result, 'test')).toBe(0);
	});
});

// The issue's documents: an A4 page with 1134 twip margins, a line with a note reference, then the
// last paragraph (space after 10 pt) whose space before brings it within 10 pt of the separator,
// then a `pageBreakBefore` paragraph: 2 pages when the last paragraph stays, 3 when it moves.
// Word 16 moves it in mode 15 only. The thresholds differ from Word's by the test font's metrics.
const docMeasurer = { widthOf: (text: string) => text.length * 7, lineHeightOf: () => 20 };
function pageCount(
	mode: number | undefined,
	spaceBeforePt: number,
	last: 'picture' | 'text',
	spaceAfterTwips = 200,
): number {
	const margin = 1134 / 15;
	const model: DocumentModel = {
		page: {
			width: 11906 / 15,
			height: 16838 / 15,
			marginLeft: margin,
			marginRight: margin,
			marginTop: margin,
			marginBottom: margin,
		},
		warnings: [],
		...(mode === undefined ? {} : { compatibilityMode: mode }),
		blocks: [
			{
				type: 'paragraph',
				id: 'ref',
				runs: [{ text: 'Note ' }, { text: '', noteReference: { kind: 'footnote', id: '2' } }],
			},
			{
				type: 'paragraph',
				id: 'last',
				spacingBeforeTwips: twips(spaceBeforePt * 20),
				spacingAfterTwips: twips(spaceAfterTwips),
				runs:
					last === 'picture'
						? [
								{
									text: '',
									image: {
										partName: 'word/media/image.png',
										relId: 'rImg',
										contentType: 'image/png',
										widthPx: (100 * 4) / 3,
										heightPx: (100 * 4) / 3,
									},
								},
							]
						: [{ text: 'Last' }],
			},
			{ type: 'paragraph', id: 'next', pageBreakBefore: true, runs: [{ text: 'Next' }] },
		],
		footnotes: [{ id: '2', blocks: [{ type: 'paragraph', id: 'n', runs: [{ text: 'Note' }] }] }],
	};
	return layoutDocumentModel(model, docMeasurer).pages.length;
}

describe('the last paragraph above a note by compatibility mode (#1095)', () => {
	it.each([
		['a, mode 15, picture', 3, 15, 582, 'picture'],
		['mode 15, text line', 3, 15, 668, 'text'],
		['b, mode 14, picture', 2, 14, 582, 'picture'],
		['c, mode 14, text line', 2, 14, 668, 'text'],
		['b in mode 12', 2, 12, 582, 'picture'],
		['c in mode 11', 2, 11, 668, 'text'],
		['c with no mode (legacy profile)', 2, undefined, 668, 'text'],
	] as const)('%s: %i pages', (_name, pages, mode, spaceBeforePt, last) => {
		expect(pageCount(mode, spaceBeforePt, last)).toBe(pages);
	});

	it('keeps it in mode 14 as long as it would stay with no space after', () => {
		for (const last of ['picture', 'text'] as const)
			for (const spaceBeforePt of [570, 580, 586, 590, 660, 668, 672, 676])
				expect(pageCount(14, spaceBeforePt, last)).toBe(pageCount(14, spaceBeforePt, last, 0));
	});
});
