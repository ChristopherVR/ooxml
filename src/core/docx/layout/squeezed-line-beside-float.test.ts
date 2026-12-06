// A justified line that keeps its last word by squeezing its spaces, when a square-wrapped float
// splits it, keeps its words in order after the float. Word 16 starts such a line after the float
// and ends it at the right margin; filling the width of the part before the float instead packed the
// whole line into that part, its words overlapping in reverse order.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { layoutDocumentModel } from './index';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const TEXT =
	'The quick brown fox jumps over the lazy dog while seven wizards quickly judge boxing matches near the old harbour wall.';
const FLOAT_LEFT_EMU = 1293363;
const FLOAT_WIDTH_EMU = 1701165;
/** The picture and its 114300-EMU right distance, in px from the column's left edge. */
const FLOAT_LEFT_PX = FLOAT_LEFT_EMU / 9525;
const FLOAT_RIGHT_PX = (FLOAT_LEFT_EMU + FLOAT_WIDTH_EMU + 114300) / 9525;

function anchor(): string {
	const extent = `cx="${FLOAT_WIDTH_EMU}" cy="8890000"`;
	return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>${FLOAT_LEFT_EMU}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent ${extent}/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}

/** Justified paragraphs indented to start just left of the float, one per right indent (twips). */
async function lines(rightIndents: readonly number[]) {
	const run = '<w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:sz w:val="22"/></w:rPr>';
	const paragraphs = rightIndents
		.map(
			(right, index) =>
				`<w:p><w:pPr><w:ind w:left="1985" w:right="${right}"/><w:jc w:val="both"/></w:pPr>${index === 0 ? anchor() : ''}<w:r>${run}<w:t xml:space="preserve">${TEXT}</w:t></w:r></w:p>`,
		)
		.join('');
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${paragraphs}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1417" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>',
	);
	zip.file('word/media/p.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]));
	zip.file(
		'word/settings.xml',
		`<w:settings ${NS}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { pages } = layoutDocumentModel(model, createEstimatedMeasurer());
	// The picture spans the first page's whole text height: every line there is beside it.
	return pages[0]!.columns.flatMap((column) =>
		column.blocks.flatMap((block) =>
			block.kind === 'paragraph'
				? block.lines.map((line) => line.fragments.filter((fragment) => fragment.text.trim()))
				: [],
		),
	);
}

describe('squeezed justified line beside a square-wrapped float', () => {
	it('keeps the words of every line in order and clear of the float', async () => {
		const rightIndents = Array.from({ length: 31 }, (_, index) => -200 + index * 20);
		const besideFloat = await lines(rightIndents);
		expect(besideFloat.length).toBeGreaterThan(rightIndents.length);
		for (const fragments of besideFloat) {
			const lefts = fragments.map((fragment) => fragment.xPx);
			expect(lefts).toEqual([...lefts].sort((a, b) => a - b));
			expect(lefts.filter((x) => x > FLOAT_LEFT_PX && x < FLOAT_RIGHT_PX - 1)).toEqual([]);
		}
	});
});
