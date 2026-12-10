import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

// R-tab-mot-long.docx (Word 16, Times New Roman 10, 453.5 pt lines): a word wider than a whole line
// that comes after the tabs starting a line breaks right after them. 36's FILLIN « Remplissage »
// glued to 150 dots: line 1 ends at « : », line 2 is the tab (stop at 3.6 pt) and the start of the
// word, cut where the line ends. A short text before the tab keeps its line; the tab and the word go
// down together (#420), and the word breaks after the tab there.
describe('a word wider than the line after the tabs that start it', () => {
	const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
	const r = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
	const tab = '<w:r><w:tab/></w:r>';
	const fillin = (result: string) =>
		'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> FILLIN </w:instrText></w:r>' +
		`<w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
	const dots = '.'.repeat(150);
	async function layout(runs: string, tabs = '') {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body><w:p><w:pPr>${tabs}<w:spacing w:after="0"/></w:pPr>${runs}</w:p>` +
				'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>',
		);
		zip.file(
			'word/settings.xml',
			`<w:settings xmlns:w="${W}"><w:defaultTabStop w:val="708"/></w:settings>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		// 6 px a character: the dots are 900 px, the line 604.7 px.
		const measurer: TextMeasurer = {
			widthOf: (text) => [...text].length * 6,
			lineHeightOf: (font) => font.sizePx * 1.15,
		};
		const block = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
		if (block.kind !== 'paragraph') throw new Error('paragraph expected');
		return block.lines.map((line) => line.fragments.map((f) => f.text).join(''));
	}
	const tabs36 =
		'<w:tabs><w:tab w:val="clear" w:pos="708"/><w:tab w:val="left" w:pos="72"/></w:tabs>';
	const filled = 'x'.repeat(98) + ' :';

	it('breaks a field glued to its dots after the tab, not below it (36)', async () => {
		const lines = await layout(r(filled) + r(' ') + tab + fillin('Remplissage') + r(dots), tabs36);
		expect(lines[0]!.trim()).toBe(filled);
		expect(lines[1]!.replaceAll('\t', '').startsWith('Remplissage...')).toBe(true);
	});

	it('breaks a single overlong word after a tab that starts the paragraph', async () => {
		const lines = await layout(tab + r('Remplissage' + dots));
		expect(lines[0]!.replaceAll('\t', '').startsWith('Remplissage...')).toBe(true);
	});

	it('takes the tab down with the word after a short text, and breaks it there', async () => {
		const lines = await layout(r('abc') + tab + r('Remplissage' + dots));
		expect(lines[0]!.trim()).toBe('abc');
		expect(lines[1]!.replaceAll('\t', '').startsWith('Remplissage...')).toBe(true);
	});
});
