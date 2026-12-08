import { describe, expect, it } from 'vitest';
import type { DocumentModel, Paragraph } from '../model';
import { layoutDocumentModel } from './layout';

const measure = { widthOf: (s: string) => s.length * 7, lineHeightOf: () => 20 };
const para = (id: string): Paragraph => ({ type: 'paragraph', id, runs: [{ text: id }] });
const ref = (id: string): Paragraph => ({
	...para('ref' + id),
	runs: [{ text: 'Body note ' }, { text: '', noteReference: { kind: 'footnote', id } }],
});

function pagesFor(compatibilityMode: number, head: number) {
	const model: DocumentModel = {
		page: { width: 360, height: 236, marginLeft: 0, marginRight: 0, marginTop: 0, marginBottom: 0 },
		warnings: [],
		compatibilityMode,
		blocks: [para('intro'), ref('2'), ref('3'), para('tail')],
		footnotes: [
			{ id: '2', blocks: Array.from({ length: head }, (_, i) => para('a' + i)) },
			{ id: '3', blocks: [para('b0'), para('b1'), para('b2')] },
		],
	};
	const { pages } = layoutDocumentModel(model, measure);
	return {
		reference: pages.findIndex((page) =>
			page.columns.some((column) => column.blocks.some((block) => block.blockId === 'ref3')),
		),
		lines: pages.map((page) =>
			(page.footnotes ?? [])
				.filter((note) => note.id === '3')
				.flatMap((note) => note.paragraphs)
				.reduce((sum, block) => sum + block.lines.length, 0),
		),
	};
}

describe('a footnote following an earlier note on the same page (#800)', () => {
	it.each([14, 15])('keeps the later reference when one note line fits (mode %i)', (mode) => {
		expect(pagesFor(mode, 7)).toEqual({ reference: 0, lines: [1, 2] });
	});
	it('lets mode 14 keep the later reference and defer the whole note', () => {
		expect(pagesFor(14, 8)).toEqual({ reference: 0, lines: [0, 3] });
	});
	it('does not extend mode 14 deferral to mode 12', () => {
		expect(pagesFor(12, 8)).toEqual({ reference: 1, lines: [0, 3] });
	});
	it('moves the later reference in mode 15 if none of its note fits', () => {
		expect(pagesFor(15, 8)).toEqual({ reference: 1, lines: [0, 3] });
	});
	it.each([14, 15])('moves the later reference if the body line cannot fit (mode %i)', (mode) => {
		expect(pagesFor(mode, 9)).toEqual({ reference: 1, lines: [0, 3] });
	});
});
