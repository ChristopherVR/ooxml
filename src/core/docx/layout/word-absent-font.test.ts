import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
// The browser's Noto Sans Symbols: 1.48 + 0.57 em.
const LINE: Record<string, number> = { 'Noto Sans Symbols': 2.05, Calibri: 1.222, Cambria: 1.172 };

async function docx(bulletFont: string, fontTable: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="28"/></w:rPr><w:t>Hx</w:t></w:r></w:p><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${bulletFont}" w:hAnsi="${bulletFont}"/><w:sz w:val="28"/></w:rPr><w:t>Hx</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	zip.file('word/fontTable.xml', `<w:fonts xmlns:w="${W}">${fontTable}</w:fonts>`);
	zip.file(
		'word/numbering.xml',
		`<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="●"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="${bulletFont}" w:hAnsi="${bulletFont}" w:cs="${bulletFont}"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.5,
	lineHeightOf: (font) => font.sizePx * (LINE[font.family] ?? 1.3),
	ascentOf: (font) => font.sizePx * (LINE[font.family] ?? 1.3) * 0.75,
};

async function lines(bulletFont: string, fontTable: string) {
	const { model } = await loadDocx(await docx(bulletFont, fontTable));
	const page = layoutDocumentModel(model, measurer).pages[0]!;
	return page.columns[0]!.blocks.map((block) => {
		const { lines } = block as unknown as {
			lines: { heightPx: number; fragments: { text?: string; fontFamily?: string }[] }[];
		};
		return {
			height: +(lines[0]!.heightPx * 0.75).toFixed(1),
			fonts: lines[0]!.fragments
				.filter((fragment) => fragment.text?.trim())
				.map((fragment) => `${fragment.text}|${fragment.fontFamily}`),
		};
	});
}

describe('a font Word lacks', () => {
	it('draws Noto Sans Symbols with its font table alternate, on that face’s line (M-150)', async () => {
		const [bullet, text] = await lines(
			'Noto Sans Symbols',
			'<w:font w:name="Noto Sans Symbols"><w:altName w:val="Calibri"/><w:charset w:val="00"/><w:family w:val="auto"/><w:pitch w:val="default"/></w:font>',
		);
		expect(bullet!.fonts).toEqual(['●|Calibri', 'Hx|Calibri']);
		expect(bullet!.height).toBe(17.1);
		expect(text!.fonts).toEqual(['Hx|Calibri']);
	});

	it('draws Noto Sans Symbols the font table does not list with Word’s default face', async () => {
		const [bullet] = await lines('Noto Sans Symbols', '');
		expect(bullet!.fonts[0]).toBe('●|Cambria');
		expect(bullet!.height).toBe(17.1);
	});
});
