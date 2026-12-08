import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer, layoutDocumentModel } from './index';

// Word 16 (compatibility mode 15), Times New Roman 12 pt text followed by tabs that wrap past the
// right margin: the last line, which holds only tabs and the paragraph mark, is as tall as the
// paragraph mark's font, whatever the size of the tabs. A wrapped line of tabs before it keeps the
// text's height. Measured from Word's PDF: a 16 pt mark adds 4.68 pt, an 8 pt mark takes 4.56 pt
// off, 16 pt tabs with a 12 pt mark add nothing.
const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rels = 'http://schemas.openxmlformats.org/package/2006/relationships';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function lineHeights(
	mark: string,
	tabs: number,
	tabSize = '',
	compact = false,
): Promise<number[]> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	const tab = `<w:r>${tabSize && `<w:rPr><w:sz w:val="${tabSize}"/></w:rPr>`}<w:tab/></w:r>`;
	const text = '<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Some words here</w:t>';
	const body = compact
		? text + '<w:tab/>'.repeat(tabs) + '</w:r>'
		: text + '</w:r>' + tab.repeat(tabs);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body><w:p><w:pPr><w:spacing w:after="0"/><w:rPr>${mark}</w:rPr></w:pPr>${body}</w:p><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const [page] = layoutDocumentModel(model, createFakeMeasurer()).pages;
	const [block] = page?.columns[0]?.blocks ?? [];
	return block?.kind === 'paragraph' ? block.lines.map((line) => line.heightPx) : [];
}

it('makes a last line of wrapped tabs as tall as the paragraph mark', async () => {
	const [text, plain] = await lineHeights('<w:sz w:val="24"/>', 14);
	expect(plain).toBe(text);
	const [, large] = await lineHeights('<w:b/><w:sz w:val="32"/>', 14);
	const [, small] = await lineHeights('<w:sz w:val="16"/>', 14);
	expect(large).toBeCloseTo((text! * 32) / 24, 5);
	expect(small).toBeCloseTo((text! * 16) / 24, 5);
});

it('does not size that line by its tabs, nor a wrapped line of tabs before it', async () => {
	const [text, last] = await lineHeights('<w:sz w:val="24"/>', 14, '32');
	expect(last).toBe(text);
	const heights = await lineHeights('<w:b/><w:sz w:val="32"/>', 26);
	expect(heights).toHaveLength(3);
	expect(heights[1]).toBe(heights[0]);
	expect(heights[2]).toBeCloseTo((heights[0]! * 32) / 24, 5);
});

it('sizes wrapped tabs that share the text run by the paragraph mark', async () => {
	const [text, last] = await lineHeights('<w:sz w:val="32"/>', 14, '', true);
	expect(last).toBeCloseTo((text! * 32) / 24, 5);
});
