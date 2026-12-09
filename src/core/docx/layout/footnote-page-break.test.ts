import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };
const pPr = '<w:pPr><w:spacing w:after="0"/></w:pPr>';
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const pageBreak = '<w:r><w:br w:type="page"/></w:r>';

async function noteLines(note: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body><w:p>${pPr}${text('Claim')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p><w:sectPr><w:pgSz w:w="4500" w:h="9000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${w}"><w:footnote w:type="separator" w:id="-1"><w:p>${pPr}<w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="2">${note}</w:footnote></w:footnotes>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const result = layoutDocumentModel(model, measurer);
	expect(result.pages).toHaveLength(1);
	const [footnote] = result.pages[0]!.footnotes!;
	return (footnote!.blocks ?? footnote!.paragraphs).map((block) =>
		block.kind === 'paragraph' ? block.lines.length : -1,
	);
}

describe('page breaks in footnotes', () => {
	it('end a footnote line as a text-wrapping break does (M-93)', async () => {
		// A paragraph holding only a page break: the break's line, then the paragraph mark's.
		expect(
			await noteLines(`<w:p>${pPr}${text('Source')}</w:p><w:p>${pPr}${pageBreak}</w:p>`),
		).toEqual([1, 2]);
		// Inside the text the break only starts a new line and never a page.
		expect(
			await noteLines(`<w:p>${pPr}${text('Before')}${pageBreak}${text('After')}</w:p>`),
		).toEqual([2]);
	});
});
