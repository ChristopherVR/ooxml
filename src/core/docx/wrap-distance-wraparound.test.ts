import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { layoutDocumentModel } from './layout/layout';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };

async function lineShapeDocument(dist: string) {
	const zip = new JSZip();
	const anchor = `<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="${dist}" distB="${dist}" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>71754</wp:posOffset></wp:positionV><wp:extent cx="5000000" cy="0"/><wp:effectExtent l="0" t="0" r="0" b="19050"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="4" name="Connector"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
	const lines = Array.from(
		{ length: 5 },
		(_, index) =>
			`<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>Line ${index}</w:t></w:r></w:p>`,
	).join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body><w:p><w:pPr><w:spacing w:after="0"/></w:pPr>${anchor}<w:r><w:t>Anchor</w:t></w:r></w:p>${lines}<w:sectPr><w:pgSz w:w="12000" w:h="16000"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr></w:body></w:document>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

describe('wrap distances written as unsigned -1', () => {
	it('keep no clear space, as Word reads them (3172)', async () => {
		const model = await lineShapeDocument('4294967295');
		const pages = layoutDocumentModel(model, measurer).pages;
		expect(pages).toHaveLength(1);
		const anchor = model.blocks[0]!;
		if (anchor.type !== 'paragraph') throw new Error('expected a paragraph');
		const image = anchor.runs.find((run) => run.image)!.image!;
		expect(image.placement?.wrapVerticalPx?.top ?? 0).toBe(0);
		expect(image.placement?.wrapVerticalPx?.bottom ?? 0).toBeLessThan(5);
	});
});
