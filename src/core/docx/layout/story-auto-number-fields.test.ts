import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import { computedFields, MAIN_DOCUMENT_ONLY } from '../computed-fields';
import { loadDocx, type DocumentModel, type Paragraph } from '../index';
import { createFakeMeasurer, createPageStories, layoutDocumentModel } from './index';
import type { LayoutBlockBox, LayoutPageBox } from './result';
import { storyTextBoxLayouts } from './story-flow';
import { at } from './test-helpers';
import { storyTextBoxes } from './text-box-layout';

// `story-fields.docx` was made with Word 16.0.20625 (automation): AUTONUM, AUTONUMLGL, AUTONUMOUT
// and LISTNUM fields in the header, footer, footnotes and two text boxes. Word saves these fields
// without results; what it draws was read from its PDF export:
//   header   "1)H-a", "2)H-b", then "Main Document Only." in bold before "H-bold" (AUTONUM)
//   footer   "3)F-a" (one count with the header)
//   notes    "1) N1-a", "2) N2-a" (one count through the footnotes)
//   boxes    "1)B1-a", "2)B2-a" (one count through the text boxes)
// Other stories than the main document show "Main Document Only." for the automatic number
// fields in bold, even in bold text.
const measurer = createFakeMeasurer();

const lineTexts = (blocks: readonly LayoutBlockBox[]) =>
	blocks.flatMap((block) =>
		block.kind === 'paragraph'
			? block.lines.map((line) => line.fragments.map((fragment) => fragment.text).join(''))
			: [],
	);

async function open() {
	const { model } = await loadDocx(
		await readFile(new URL('../__fixtures__/computed-fields/story-fields.docx', import.meta.url)),
	);
	const { pages } = layoutDocumentModel(model, measurer);
	return { model, pages, stories: createPageStories(model, pages, measurer) };
}

const bold = (blocks: readonly LayoutBlockBox[]) =>
	blocks.flatMap((block) =>
		block.kind === 'paragraph'
			? block.lines.flatMap((line) =>
					line.fragments
						.filter((fragment) => fragment.text.trim() !== '')
						.map((fragment) => fragment.bold),
				)
			: [],
	);

const noteTexts = (page: LayoutPageBox) =>
	(page.footnotes ?? []).map((note) => lineTexts(note.paragraphs as LayoutBlockBox[]).join('|'));

describe('number fields outside the main document (Word 16.0.20625)', () => {
	it('counts LISTNUM in a header and shows the automatic numbers as a bold error', async () => {
		const { stories } = await open();
		const header = at(stories(0), 0).blocks;
		const texts = lineTexts(header);
		expect(texts.slice(0, 2)).toEqual(['1)H-a', '2)H-b']);
		expect(texts[2]).toBe('Main Document Only.H-bold');
		// Word draws the error in bold even where the paragraph is bold already.
		expect(bold(header).slice(-3)).toEqual([true, true, true]);
	});

	it('counts LISTNUM through the header and footer, and through the text boxes', async () => {
		const { model, stories } = await open();
		expect(lineTexts(at(stories(0), 1).blocks)).toContain('3)F-a');
		const boxes = storyTextBoxLayouts(model, model.blocks, measurer);
		const texts = storyTextBoxes(model.blocks).flatMap((box) =>
			lineTexts(boxes.layout(box)?.blocks ?? []),
		);
		expect(texts).toEqual(expect.arrayContaining(['1)B1-a', '2)B2-a']));
	});

	it('computes the fields of footnotes as one story', async () => {
		const { pages } = await open();
		expect(noteTexts(at(pages, 0))).toEqual(['1)1 N1-a', '2)2 N2-a']);
	});

	it('computes LISTNUM and AUTONUM across endnotes as one story in reference order', () => {
		const endnoteParagraph = (id: string, instr: string, text: string): Paragraph => ({
			type: 'paragraph',
			id,
			runs: [
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: instr },
				{ text: '', fieldChar: 'end' },
				{ text },
			],
		});
		const model = {
			blocks: [
				{
					type: 'paragraph',
					id: 'body-1',
					runs: [
						{ text: 'Body' },
						{ text: '', noteReference: { kind: 'endnote', id: '2' } },
						{ text: ' and' },
						{ text: '', noteReference: { kind: 'endnote', id: '1' } },
					],
				},
			],
			endnotes: [
				{
					id: '1',
					blocks: [
						endnoteParagraph('en-1', ' LISTNUM ', ' second-ref'),
						endnoteParagraph('en-1b', ' AUTONUM ', ' after-auto'),
					],
				},
				{
					id: '2',
					blocks: [endnoteParagraph('en-2', ' LISTNUM ', ' first-ref')],
				},
			],
			page: {
				width: 816,
				height: 1056,
				marginTop: 96,
				marginRight: 96,
				marginBottom: 96,
				marginLeft: 96,
			},
			warnings: [],
		} as DocumentModel;
		const { pages } = layoutDocumentModel(model, measurer);
		const texts = pages.flatMap((page) =>
			page.columns.flatMap((column) => lineTexts(column.blocks)),
		);
		expect(texts).toContain('1) first-ref');
		expect(texts).toContain('2) second-ref');
		expect(texts).toContain('Main Document Only. after-auto');
	});

	it.each(['AUTONUM', 'AUTONUMLGL \\e', 'AUTONUMOUT'])(
		'shows %s as an error in a text box, a note or a header',
		(code) => {
			const paragraph: Paragraph = { type: 'paragraph', id: 'p', runs: [] };
			const model = {
				blocks: [paragraph],
				page: {
					width: 816,
					height: 1056,
					marginTop: 96,
					marginRight: 96,
					marginBottom: 96,
					marginLeft: 96,
				},
				warnings: [],
			} as DocumentModel;
			const field = { from: 0, instr: ` ${code} ` };
			expect(computedFields(model, { story: true }).result(field, paragraph)).toEqual({
				text: MAIN_DOCUMENT_ONLY,
				bold: true,
			});
			expect(computedFields(model).result(field, paragraph)).toBeUndefined();
		},
	);
});
