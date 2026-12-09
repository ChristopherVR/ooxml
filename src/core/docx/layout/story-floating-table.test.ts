import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer, createPageStories, layoutDocumentModel } from './index';
import { at } from './test-helpers';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rel = 'http://schemas.openxmlformats.org/package/2006/relationships';

async function footerTablePackage() {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${r}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="${rel}"><Relationship Id="rId2" Type="${r}/footer" Target="footer1.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}" xmlns:r="${r}"><w:body><w:p><w:r><w:t>body</w:t></w:r></w:p><w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/footer1.xml',
		`<w:ftr xmlns:w="${w}"><w:tbl><w:tblPr><w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpXSpec="center" w:tblpYSpec="bottom"/><w:tblW w:w="3000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>pied</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:ftr>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

// 2462, R-pied-tableau-flottant (Word 16): a footer's floating table aligned to the bottom and the
// centre of the page is drawn there; ooxml left it on the footer's measuring page, a million
// pixels down, so it never showed.
it('places a footer table aligned to the page on the physical page', async () => {
	const measure = createFakeMeasurer();
	const { model } = await loadDocx(await footerTablePackage());
	const page = at(layoutDocumentModel(model, measure).pages, 0);
	const footer = at(createPageStories(model, [page], measure)(0), 0);
	const table = at(
		footer.blocks.filter((box) => box.kind === 'table' && box.floating),
		0,
	);
	expect(footer.y + table.yPx + table.heightPx).toBeCloseTo(page.heightPx);
	const width = table.kind === 'table' ? (table.widthPx ?? 0) : 0;
	expect(footer.x + (table.kind === 'table' ? (table.xPx ?? 0) : 0) + width / 2).toBeCloseTo(
		page.widthPx / 2,
	);
});
