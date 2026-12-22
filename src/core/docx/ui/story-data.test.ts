// The blocks of notes, headers and footers, which a co-author's editor can put anything into.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx } from '../index';
import type { Block, DocumentModel, Paragraph, Table } from '../model';
import { WORD_NS } from '../xml';
import { sectionPartsJson } from './header-footer-history';
import { parseNoteParts } from './note-data';
import { notePartsJson } from './note-parts';
import { parseSectionParts } from './section-part-data';
import { checkedBlocks } from './story-data';

const paragraph = (fields: object = {}): Paragraph => ({
	type: 'paragraph',
	id: 'n',
	runs: [{ text: 'note' }],
	...fields,
});
const table = (fields: object = {}, cell: object = {}): Table => ({
	type: 'table',
	id: 't',
	rows: [[{ paragraphs: [paragraph()], ...cell }]],
	...fields,
});
/** A document whose only footnote holds what is read of `blocks`. */
function noted(blocks: Block[]): DocumentModel {
	const model = createDocument();
	const reference = { text: '', noteReference: { kind: 'footnote' as const, id: '1' } };
	model.blocks = [paragraph({ id: 'p', runs: [{ text: 'body' }, reference] })];
	return { ...model, ...parseNoteParts(JSON.stringify({ footnotes: [{ id: '1', blocks }] })) };
}

const bad: Record<string, Block> = {
	'a paragraph': paragraph({
		align: 5,
		direction: 'up',
		markRevision: null,
		bookmarks: 5,
		bookmarkAnchors: null,
		tabStops: [null],
		sourceParagraphPropertiesXml: 5,
		spacingBeforeTwips: -1.5,
		formatRevision: { kind: 'paragraphChange', author: 'a', previousParagraphPropertiesXml: 'x' },
	}),
	'a run': paragraph({
		runs: [
			{
				text: 'note',
				language: 'x',
				eastAsiaLanguage: 'x',
				formatRevision: { kind: 'formatChange', author: 'a', id: '1' },
			},
		],
	}),
	'a table': table({ grid: 5, widthTwips: 'x', rowProperties: [null], look: null }),
	'a cell': table(
		{},
		{
			gridSpan: 'x',
			shadingFill: 'x',
			shadingThemeFill: null,
			formatRevision: {
				kind: 'cellChange',
				author: 'a',
				id: '1',
				previousProperties: { shadingFill: 5, widthTwips: null },
			},
		},
	),
	'a paragraph of a cell': table({}, { paragraphs: [paragraph({ align: 'x', bookmarks: {} })] }),
	'a table in a cell': table({}, { sourceBlocks: [paragraph(), table({ alignment: 5 })] }),
};

describe('the blocks of notes, headers and footers', () => {
	it.each(Object.entries(bad))('leaves out the bad values of %s, so it saves', async (_, block) => {
		const { model } = await loadDocx(await saveDocx(noted([block, paragraph()])));
		expect(JSON.stringify(model.footnotes)).toContain('"note"');
	});

	it('leaves out a cell span no file has, which saving would walk column by column', () => {
		const [checked] = checkedBlocks([
			table({ rowProperties: [{ gridBefore: 1e9, header: true }] }, { gridSpan: 1e9 }),
		]);
		expect(checked).toEqual(table({ rowProperties: [{ header: true }] }));
	});

	it('leaves out a note with a table where a paragraph of a cell belongs', () => {
		const blocks = [table({}, { paragraphs: [table()] })];
		const json = JSON.stringify({ footnotes: [{ id: '1', blocks }] });
		expect(parseNoteParts(json).footnotes).toEqual([]);
	});

	it('keeps the good values next to a bad one', () => {
		const [checked] = checkedBlocks([
			paragraph({ align: 'center', direction: 'up', bookmarks: ['a'], keepNext: true }),
		]);
		expect(checked).toEqual(paragraph({ align: 'center', bookmarks: ['a'], keepNext: true }));
	});

	it('keeps tables and paragraphs in controls in a cell, and controls of rows', async () => {
		const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
		const sdt = (id: number, content: string) =>
			`<w:sdt><w:sdtPr><w:tag w:val="t${id}"/><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
		const row = (content: string) => `<w:tr><w:tc>${content}</w:tc></w:tr>`;
		const grid = '<w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>';
		const inner = `<w:tbl>${grid}${sdt(4, row(p('deep')))}</w:tbl>`;
		const content =
			`<w:tbl>${grid}${sdt(1, row(sdt(2, sdt(3, inner) + p('in')) + p('after')))}</w:tbl>` +
			p('end');
		const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}" xmlns:r="${rels}"><w:body><w:p><w:r><w:t>body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr></w:body></w:document>`,
		);
		zip.file(
			'word/footnotes.xml',
			`<w:footnotes xmlns:w="${WORD_NS}"><w:footnote w:id="1">${content}</w:footnote></w:footnotes>`,
		);
		zip.file('word/header1.xml', `<w:hdr xmlns:w="${WORD_NS}">${content}</w:hdr>`);
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rels}/footnotes" Target="footnotes.xml"/><Relationship Id="rId2" Type="${rels}/header" Target="header1.xml"/></Relationships>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const [notes, headers] = [notePartsJson(model), sectionPartsJson(model.sections)];
		for (const json of [notes, headers]) {
			for (const id of [1, 2, 3, 4]) expect(json).toContain(`"tag":"t${id}"`);
			expect(json).toContain('"deep"');
			expect(json).toContain('"outerContentControls"');
		}
		expect(notePartsJson(parseNoteParts(notes))).toBe(notes);
		expect(JSON.stringify(parseSectionParts(headers))).toBe(headers);
	});
});
