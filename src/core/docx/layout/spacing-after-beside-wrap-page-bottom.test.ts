// Word 16: an anchor paragraph holds a square-wrapped picture, five empty paragraphs follow beside it,
// then a last one with 6 pt after whose line ends 4 pt above the bottom margin. Before mode 15 Word
// moves that last paragraph to the next page while the picture still runs beside its line; from mode
// 15 on, or with the picture ending above the line, the line stays.
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import { lineBoxesFor } from './wrap';

const NS =
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
const monospace: TextMeasurer = {
	widthOf: (text, font) => [...text].length * font.sizePx * 0.6,
	lineHeightOf: (font) => font.sizePx * 1.15,
};
const exact = (after = 0) =>
	`<w:pPr><w:spacing w:before="0" w:after="${after}" w:line="240" w:lineRule="exact"/></w:pPr>`;

function picture(heightPt: number): string {
	const extent = `cx="3810000" cy="${heightPt * 12700}"`;
	return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent ${extent}/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}

it.each([
	[14, 80, '', ''],
	[14, 80, 'Last', 'Last'],
	[15, 80, '', 'Next'],
	[14, 60, '', 'Next'],
])(
	'in mode %i with a %i pt picture, the last paragraph %j beside it leaves %j first on page 2',
	async (mode, heightPt, last, firstOnPage2) => {
		// 72 pt top margin, 609.9 pt spacer, 12 pt lines: the last line ends at 765.9 pt, 4 pt above
		// the bottom margin.
		const body =
			'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="12198" w:lineRule="exact"/></w:pPr><w:r><w:t>Spacer</w:t></w:r></w:p>' +
			`<w:p>${exact()}${picture(heightPt)}<w:r><w:t>Anchor</w:t></w:r></w:p>` +
			`<w:p>${exact()}</w:p>`.repeat(5) +
			`<w:p>${exact(120)}${last ? `<w:r><w:t>${last}</w:t></w:r>` : ''}</w:p>` +
			`<w:p>${exact()}<w:r><w:t>Next</w:t></w:r></w:p>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1134" w:bottom="1440" w:left="1134"/></w:sectPr></w:body></w:document>`,
		);
		zip.file(
			'word/_rels/document.xml.rels',
			'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/></Relationships>',
		);
		zip.file('word/media/p.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]));
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		model.compatibilityMode = mode;
		const { pages } = layoutDocumentModel(model, monospace);
		const first = pages[1]!.columns[0]!.blocks.find((block) => block.kind === 'paragraph');
		const text =
			first?.kind === 'paragraph'
				? first.lines.flatMap((line) => line.fragments.map((fragment) => fragment.text)).join('')
				: undefined;
		expect(text?.trim()).toBe(firstOnPage2);
	},
);

it('does not treat a wrapped table or text frame as a picture beside the line', () => {
	const exclusion = { xPx: 20, yPx: 0, widthPx: 120, heightPx: 60, topAndBottom: false };
	const box = (kind: Parameters<typeof lineBoxesFor>[0][number]) =>
		lineBoxesFor([kind], 0, 0, 350)(10, 20, true);
	for (const result of [
		box({ ...exclusion, fromTable: true }),
		box({ ...exclusion, fromTextFrame: true }),
	]) {
		expect(result.leftInsetPx).toBeGreaterThan(0);
		expect(result.besideWrappedDrawing).toBeUndefined();
	}
	expect(box(exclusion).besideWrappedDrawing).toBe(true);
});
