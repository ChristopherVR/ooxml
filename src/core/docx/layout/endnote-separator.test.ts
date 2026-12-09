import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };
const pPr = '<w:pPr><w:spacing w:after="0"/></w:pPr>';
const line = (text: string, extra = '') => `<w:p>${pPr}<w:r><w:t>${text}</w:t></w:r>${extra}</w:p>`;

async function endnoteDocument(separator: boolean) {
	const zip = new JSZip();
	// Page body: 100 px = 5 lines of 20 px. Four body lines leave room for one more line.
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body>${line('Claim', '<w:r><w:endnoteReference w:id="2"/></w:r>')}${line('Two')}${line('Three')}${line('Four')}<w:sectPr><w:pgSz w:w="4500" w:h="1500"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/endnotes.xml',
		`<w:endnotes xmlns:w="${w}">${separator ? `<w:endnote w:type="separator" w:id="-1"><w:p>${pPr}<w:r><w:separator/></w:r></w:p></w:endnote>` : ''}<w:endnote w:id="2">${line('Source')}</w:endnote></w:endnotes>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

const texts = (page: ReturnType<typeof layoutDocumentModel>['pages'][number]) =>
	page.columns.flatMap((column) =>
		column.blocks.map((block) =>
			block.kind === 'paragraph'
				? block.lines
						.flatMap((l) =>
							l.fragments.map((f) => (f.object?.noteSeparator ? '[separator]' : f.text)),
						)
						.join('')
				: '',
		),
	);

describe('endnote separator', () => {
	it('sets the separator story above the endnotes, which then start the next page (M-93)', async () => {
		const pages = layoutDocumentModel(await endnoteDocument(true), measurer).pages;
		expect(pages).toHaveLength(2);
		expect(texts(pages[0]!)).toEqual(['Claimi', 'Two', 'Three', 'Four']);
		expect(texts(pages[1]!)).toEqual(['[separator]', 'Source']);
	});
	it('keeps the endnotes under the text without a separator story', async () => {
		const pages = layoutDocumentModel(await endnoteDocument(false), measurer).pages;
		expect(pages).toHaveLength(1);
	});
});
