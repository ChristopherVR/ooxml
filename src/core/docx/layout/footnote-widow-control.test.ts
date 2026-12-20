// Word 16, mode 15: a note paragraph under widow and orphan control keeps two lines on each side of
// a page break, so a note of three lines does not split. When it cannot fit whole below the body,
// space after the reference paragraph included, the reference line moves to the next page.
import { describe, expect, it } from 'vitest';
import type { DocumentModel, Paragraph } from '../model';
import { twips } from '../units';
import { layoutDocumentModel } from './layout';

// Five 9-letter words fill a 360 px line: 15 make a note paragraph of three 20 px lines.
const measure = { widthOf: (s: string) => s.length * 7, lineHeightOf: () => 20 };
const words = Array.from({ length: 15 }, () => 'abcdefghi').join(' ');

function layout(
	pageHeight: number,
	note: Partial<Paragraph> = {},
	spacingAfter = 0,
	opening?: Paragraph,
) {
	const model: DocumentModel = {
		page: {
			width: 360,
			height: pageHeight,
			marginLeft: 0,
			marginRight: 0,
			marginTop: 0,
			marginBottom: 0,
		},
		warnings: [],
		compatibilityMode: 15,
		blocks: [
			{ type: 'paragraph', id: 'intro', runs: [{ text: 'intro' }] },
			{
				type: 'paragraph',
				id: 'ref',
				runs: [{ text: 'Body note ' }, { text: '', noteReference: { kind: 'footnote', id: '2' } }],
				...(spacingAfter ? { spacingAfterTwips: twips(spacingAfter) } : {}),
			},
		],
		footnotes: [
			{
				id: '2',
				blocks: [
					...(opening ? [opening] : []),
					{ type: 'paragraph', id: 'n', runs: [{ text: words }], ...note },
				],
			},
		],
	};
	const { pages } = layoutDocumentModel(model, measure);
	return {
		reference: pages.findIndex((page) =>
			page.columns.some((column) => column.blocks.some((block) => block.blockId === 'ref')),
		),
		lines: pages.map((page) =>
			(page.footnotes ?? [])
				.flatMap((footnote) => footnote.paragraphs)
				.reduce((sum, block) => sum + block.lines.length, 0),
		),
	};
}

// Two body lines and the separator leave room for two note lines on a 100 px page.
describe('a note paragraph under widow and orphan control', () => {
	it('moves its reference line rather than split three lines', () => {
		expect(layout(100)).toEqual({ reference: 1, lines: [0, 3] });
	});
	it('splits when widow and orphan control is off', () => {
		expect(layout(100, { widowControl: false })).toEqual({ reference: 0, lines: [2, 1] });
	});
	it('keeps a reference with one unprotected note line, but never without it', () => {
		expect(layout(80, { widowControl: false })).toEqual({ reference: 0, lines: [1, 2] });
		expect(layout(70, { widowControl: false })).toEqual({ reference: 1, lines: [0, 1, 2] });
	});
	it('does not borrow a second line from the next paragraph for a one-line opener', () => {
		// Word 16.0.20625, modes 14 and 15. A one-line paragraph followed by a separate
		// three-line paragraph can stay even with widow control on throughout the note.
		const first: Paragraph = { type: 'paragraph', id: 'opening', runs: [{ text: 'N1' }] };
		expect(layout(80, {}, 0, first)).toEqual({ reference: 0, lines: [1, 3] });
	});
	it('counts the space after the reference paragraph above the note', () => {
		expect(layout(112)).toEqual({ reference: 0, lines: [3] });
		expect(layout(112, {}, 120)).toEqual({ reference: 1, lines: [0, 3] });
	});
});
