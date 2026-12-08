// Word 16, mode 14: a reference line whose note cannot start on the page stays there, its note
// deferred whole, only when moving it would carry the paragraph's whole part on the page (widow
// and orphan control included). Otherwise the paragraph breaks before the line, as in mode 15.
import { describe, expect, it } from 'vitest';
import type { DocumentModel, Paragraph, TextRun } from '../model';
import { layoutDocumentModel } from './layout';

// Five 9-letter words fill a 360 px line: 15 make a paragraph of three lines.
const measure = { widthOf: (s: string) => s.length * 7, lineHeightOf: () => 20 };
const words = (count: number) => Array.from({ length: count }, () => 'abcdefghi').join(' ');
const note = (id: string): TextRun => ({ text: '', noteReference: { kind: 'footnote', id } });
const para = (id: string, runs: TextRun[], widowControl = false): Paragraph => ({
	type: 'paragraph',
	id,
	runs,
	widowControl,
});

/** Lines of paragraph `id` on each page. */
function linesOf(blocks: Paragraph[], head: number, compatibilityMode = 14) {
	const model: DocumentModel = {
		page: { width: 360, height: 236, marginLeft: 0, marginRight: 0, marginTop: 0, marginBottom: 0 },
		warnings: [],
		compatibilityMode,
		blocks,
		footnotes: [
			{
				id: '2',
				blocks: Array.from({ length: head }, (_, i) => para('a' + i, [{ text: 'a' + i }])),
			},
			{ id: '3', blocks: ['b0', 'b1', 'b2'].map((id) => para(id, [{ text: id }])) },
		],
	};
	return layoutDocumentModel(model, measure).pages.map((page) =>
		page.columns
			.flatMap((column) => column.blocks)
			.filter((block) => block.blockId === 'body' && block.kind === 'paragraph')
			.reduce((sum, block) => sum + (block.kind === 'paragraph' ? block.lines.length : 0), 0),
	);
}

const intro = para('intro', [{ text: 'intro' }]);
const earlier = para('earlier', [{ text: 'Body note ' }, note('2')]);
const later = (widow: boolean) => para('body', [{ text: words(15) + ' ' }, note('3')], widow);

describe('a mode 14 reference line whose note cannot start on the page', () => {
	it('moves to the next page when the lines above it can stay', () => {
		expect(linesOf([intro, earlier, later(false)], 6)).toEqual([2, 1]);
	});
	it('stays, its note deferred, when widow and orphan control would move the whole paragraph', () => {
		expect(linesOf([intro, earlier, later(true)], 6)).toEqual([3, 0]);
	});
	it('moves when an earlier note in the same paragraph takes the room', () => {
		const both = para('body', [
			{ text: 'Body note ' },
			note('2'),
			{ text: words(13) + ' ' },
			note('3'),
		]);
		expect(linesOf([intro, both], 7)).toEqual([2, 1]);
	});
	it('keeps the mode 15 rule', () => {
		expect(linesOf([intro, earlier, later(false)], 6, 15)).toEqual([2, 1]);
	});
});
