// A character missing from an embedded face (a Word subset) is drawn by Word in Times New Roman,
// and the line takes that font's height (3054, R-police-incorporee-7).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { obfuscateFont } from '../../opc/font-obfuscation';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const KEY = '{3A5C1F27-9B4E-4D80-A1C6-72E5D0B8F419}';
const NOTO = 'Noto Sans Symbols';

const run = (text: string, font: string) =>
	`<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (runs: string) =>
	`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${runs}</w:p>`;

// The embedded "Noto Sans Symbols" maps only space, A and B (like 3054's Latin subset, no "▪").
async function docx(paragraphs: string[]): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${paragraphs.join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/fontTable.xml',
		`<w:fonts xmlns:w="${W}" xmlns:r="${R}"><w:font w:name="${NOTO}"><w:altName w:val="Times New Roman"/><w:charset w:val="00"/><w:family w:val="auto"/><w:pitch w:val="variable"/><w:embedRegular r:id="rIdF1" w:fontKey="${KEY}"/></w:font></w:fonts>`,
	);
	zip.file(
		'word/_rels/fontTable.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdF1" Type="${R}/font" Target="fonts/font1.odttf"/></Relationships>`,
	);
	zip.file('word/fonts/font1.odttf', obfuscateFont(syntheticTrueType(), KEY));
	return zip.generateAsync({ type: 'uint8array' });
}

// The subset's line is 2.05 em (3054), Times New Roman's 1.15 em.
const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.5,
	lineHeightOf: (font) => font.sizePx * (font.family === NOTO ? 2.05 : 1.15),
	ascentOf: (font) => font.sizePx * (font.family === NOTO ? 1.6 : 0.9),
};

async function lines(paragraphs: string[]) {
	const { model } = await loadDocx(await docx(paragraphs));
	const page = layoutDocumentModel(model, measurer).pages[0]!;
	return page.columns[0]!.blocks.map((block) => {
		const { lines } = block as unknown as {
			lines: { heightPx: number; fragments: { text?: string; fontFamily?: string }[] }[];
		};
		return {
			height: +(lines[0]!.heightPx * 0.75).toFixed(2),
			fonts: lines[0]!.fragments
				.filter((fragment) => fragment.text)
				.map((fragment) => `${fragment.text}|${fragment.fontFamily}`),
		};
	});
}

describe('characters an embedded subset lacks', () => {
	it('reads which code points each embedded face maps', async () => {
		const { model } = await loadDocx(await docx([paragraph(run('A', NOTO))]));
		expect(model.embeddedFonts?.[0]?.coverage).toEqual([32, 32, 65, 66]);
	});

	it('draws them in Times New Roman, on its line, with the white space beside them', async () => {
		const [bullet, control] = await lines([
			paragraph(run('▪ ', NOTO) + run('El trabajo', 'Times New Roman')),
			paragraph(run('El trabajo', 'Times New Roman')),
		]);
		expect(bullet!.height).toBe(control!.height);
		expect(bullet!.height).toBe(13.8);
		expect(bullet!.fonts.slice(0, 2)).toEqual(['▪|Times New Roman', ' |Times New Roman']);
	});

	it('keeps the embedded face, and its line, for the characters it has', async () => {
		const [present, mixed] = await lines([
			paragraph(run('AB', NOTO) + run('El trabajo', 'Times New Roman')),
			paragraph(run('▪ A', NOTO)),
		]);
		expect(present!.height).toBe(24.6);
		expect(present!.fonts[0]).toBe(`AB|${NOTO}`);
		expect(mixed!.height).toBe(24.6);
		expect(mixed!.fonts).toEqual(['▪|Times New Roman', ' |Times New Roman', `A|${NOTO}`]);
	});
});
