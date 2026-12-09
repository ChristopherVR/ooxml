import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.5,
	lineHeightOf: (font) => font.sizePx * 1.149,
	ascentOf: (font) => font.sizePx * 0.905,
};
const mark = (align: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/>${align}</w:rPr></w:pPr></w:p>`;

it('gives an empty paragraph with a superscript or subscript mark the line of its unscaled size (M-123)', async () => {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${mark('')}${mark('<w:vertAlign w:val="superscript"/>')}${mark('<w:vertAlign w:val="subscript"/>')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const blocks = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks as unknown as {
		lines: { heightPx: number }[];
	}[];
	const heights = blocks.map((block) => +(block.lines[0]!.heightPx * 0.75).toFixed(2));
	expect(heights).toEqual([13.79, 13.79, 13.79]);
});
