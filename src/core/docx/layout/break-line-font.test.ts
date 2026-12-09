import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.5,
	lineHeightOf: (font) => font.sizePx * 1.15,
	ascentOf: (font) => font.sizePx * 0.89,
};

// Word 16, M-144 p. 5: « …INSA.<w:br/><w:br/>L'étudiant… » in an 11 pt run under a 12 pt paragraph
// mark: the empty line between the two breaks is 12.65 pt high, the 11 pt run's line, not the
// mark's 13.8 pt.
it('gives a line emptied by a line break the height of the break, not of the mark', async () => {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>INSA.</w:t><w:br/><w:br/><w:t>Suite</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const block = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0] as unknown as {
		lines: { heightPx: number }[];
	};
	expect(block.lines.map((line) => +(line.heightPx * 0.75).toFixed(2))).toEqual([
		12.65, 12.65, 12.65,
	]);
});
