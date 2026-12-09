import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from './measure';
import { layoutDocumentModel } from './layout';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

// Word 16, R-saut-numerote.docx: a numbered paragraph that holds only a page break shows no number,
// in the middle of a page or kept with the next paragraph (cases A and B); the next number goes on
// counting it (case E shows « 5. » after four such paragraphs). M-97 drew « 1. » alone on a page.
it('draws no list number for a paragraph holding only a page break', async () => {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${para('avant')}<w:p><w:pPr>${NUM}</w:pPr><w:r><w:br w:type="page"/></w:r></w:p>${para('apres')}<w:p><w:pPr>${NUM}</w:pPr><w:r><w:t>suite</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/numbering.xml',
		`<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, createFakeMeasurer());
	const texts = pages.map((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((box) =>
				box.kind === 'paragraph'
					? box.lines.map((line) => line.fragments.map((fragment) => fragment.text).join(''))
					: [],
			),
		),
	);
	expect(texts.flat().join('|')).not.toMatch(/1\./);
	expect(texts.flat().some((text) => text.startsWith('2.'))).toBe(true);
});
