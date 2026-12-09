import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { LayoutParagraphBox } from './result';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// M-104 (ANR template): Heading 1 numbers through its style; the level puts its tab at 1851 twips
// and its indent at 1851/432, the style sets 0/8 and clears the stop at 1851. Word starts the
// heading's text at the next default stop (708 twips), not at the level's 1851.
const level =
	'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Titre1"/>' +
	'<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="1851"/></w:tabs>' +
	'<w:ind w:left="1851" w:hanging="432"/></w:pPr></w:lvl>';

async function textStartTwips(styleTabs: string, ownPPr = '') {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:pStyle w:val="Titre1"/>${ownPPr}</w:pPr>` +
			'<w:r><w:t>Detailed</w:t></w:r></w:p><w:sectPr/></w:body></w:document>',
	);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
			'<w:style w:type="paragraph" w:styleId="Titre1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>' +
			`<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr>${styleTabs}<w:ind w:left="0" w:hanging="8"/></w:pPr></w:style></w:styles>`,
	);
	zip.file(
		'word/numbering.xml',
		`<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0">${level}</w:abstractNum>` +
			'<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${W}"><w:defaultTabStop w:val="708"/></w:settings>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			'<Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
			'<Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' +
			'<Relationship Id="r3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' +
			'</Relationships>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, {
		widthOf: (t) => t.replace(/\t/g, '').length * 6,
		lineHeightOf: () => 16,
	});
	const box = pages[0]!.columns[0]!.blocks[0] as LayoutParagraphBox;
	const text = box.lines[0]!.fragments.find((fragment) => fragment.text.includes('Detailed'))!;
	// Fragments sit from the paragraph's left indent (0 here).
	return Math.round((text.xPx * 1440) / 96);
}

it('drops the numbering level tab a heading style clears (M-104)', async () => {
	expect(await textStartTwips('<w:tabs><w:tab w:val="clear" w:pos="1851"/></w:tabs>')).toBe(708);
});

it('keeps the level tab when nothing clears it', async () => {
	expect(await textStartTwips('')).toBe(1851);
});

it('lets the paragraph clear the level tab of its style numbering', async () => {
	expect(await textStartTwips('', '<w:tabs><w:tab w:val="clear" w:pos="1851"/></w:tabs>')).toBe(
		708,
	);
});
