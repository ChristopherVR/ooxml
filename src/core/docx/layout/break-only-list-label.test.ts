import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from './measure';
import { layoutDocumentModel } from './layout';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
const PAGE_BREAK = '<w:r><w:br w:type="page"/></w:r>';
const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

function picture(anchored: boolean): string {
	const extent = 'cx="952500" cy="952500"';
	const graphic = `<wp:extent ${extent}/>${anchored ? '<wp:wrapSquare wrapText="bothSides"/>' : ''}<wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
	const drawing = anchored
		? `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>2000000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>${graphic}</wp:anchor>`
		: `<wp:inline distT="0" distB="0" distL="0" distR="0">${graphic}</wp:inline>`;
	return `<w:r><w:drawing>${drawing}</w:drawing></w:r>`;
}

/** The lines of a document whose second, numbered paragraph holds `content`; the fourth is numbered too. */
async function lineTexts(content: string): Promise<string[]> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${para('avant')}<w:p><w:pPr>${NUM}</w:pPr>${content}</w:p>${para('apres')}<w:p><w:pPr>${NUM}</w:pPr><w:r><w:t>suite</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>',
	);
	zip.file('word/media/p.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]));
	zip.file(
		'word/numbering.xml',
		`<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, createFakeMeasurer());
	return pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((box) =>
				box.kind === 'paragraph'
					? box.lines.map((line) => line.fragments.map((fragment) => fragment.text).join(''))
					: [],
			),
		),
	);
}

describe('list number of a paragraph holding a page break', () => {
	// Word 16, R-saut-numerote.docx: a numbered paragraph that holds only a page break shows no
	// number, in the middle of a page or kept with the next paragraph (cases A and B); the next
	// number goes on counting it (case E shows « 5. » after four such paragraphs). M-97 drew « 1. »
	// alone on a page.
	it('draws no number for a paragraph holding only a page break', async () => {
		const texts = await lineTexts(PAGE_BREAK);
		expect(texts.join('|')).not.toMatch(/1\./);
		expect(texts.some((text) => text.startsWith('2.'))).toBe(true);
	});

	it('keeps the number beside text, an inline or an anchored picture, or another break', async () => {
		const controls = [
			`<w:r><w:t>texte</w:t></w:r>${PAGE_BREAK}`,
			`${picture(false)}${PAGE_BREAK}`,
			`${picture(true)}${PAGE_BREAK}`,
			`<w:r><w:br w:type="column"/></w:r>${PAGE_BREAK}`,
			`<w:r><w:br/></w:r>${PAGE_BREAK}`,
		];
		for (const content of controls) {
			const texts = await lineTexts(content);
			expect(
				texts.some((text) => text.startsWith('1.')),
				content,
			).toBe(true);
		}
	});
});
