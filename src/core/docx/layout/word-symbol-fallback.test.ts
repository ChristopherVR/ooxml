// A symbol the run's font lacks is drawn by Word in another face, whose line the line takes
// (R-repli-symboles, -2: "■" in Calibri -> Arial, "◆" and "⇒" -> Cambria Math, "⑴" -> MS Gothic,
// "✓" -> Segoe UI Symbol).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import { wordSymbolFallbackFamily } from './word-symbol-fallback';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const LINE: Record<string, number> = {
	Calibri: 1.222,
	Arial: 1.149,
	'Cambria Math': 1.172,
	'Segoe UI Symbol': 1.33,
	'Segoe UI Emoji': 1.33,
};

const run = (text: string, font: string) =>
	`<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="144"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (runs: string, numbered = false) =>
	`<w:p><w:pPr>${numbered ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' : ''}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${runs}</w:p>`;

async function docx(paragraphs: string[]): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${paragraphs.join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	// M-143's entry: a font Word neither has nor knows, of class auto (drawn with Calibri).
	zip.file(
		'word/fontTable.xml',
		`<w:fonts xmlns:w="${W}"><w:font w:name="Unistra A"><w:panose1 w:val="02000503030000020000"/><w:charset w:val="00"/><w:family w:val="auto"/><w:pitch w:val="variable"/></w:font></w:fonts>`,
	);
	zip.file(
		'word/numbering.xml',
		`<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="⇒"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Unistra A" w:hAnsi="Unistra A"/><w:sz w:val="144"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.5,
	lineHeightOf: (font) => font.sizePx * (LINE[font.family] ?? 1.222),
	ascentOf: (font) => font.sizePx * (LINE[font.family] ?? 1.222) * 0.78,
};

async function lines(paragraphs: string[]) {
	const { model } = await loadDocx(await docx(paragraphs));
	const page = layoutDocumentModel(model, measurer).pages[0]!;
	return page.columns[0]!.blocks.map((block) => {
		const { lines } = block as unknown as {
			lines: {
				heightPx: number;
				fragments: { text?: string; fontFamily?: string }[];
			}[];
		};
		return {
			height: +(lines[0]!.heightPx * 0.75).toFixed(1),
			fonts: lines[0]!.fragments
				.filter((fragment) => fragment.text?.trim())
				.map((fragment) => `${fragment.text}|${fragment.fontFamily}`),
		};
	});
}

describe("Word's face for a symbol the run's font lacks", () => {
	it('follows the blocks R-repli-symboles measured', () => {
		expect(wordSymbolFallbackFamily('■', 'Calibri')).toBe('Arial');
		expect(wordSymbolFallbackFamily('■', 'Arial')).toBeUndefined();
		expect(wordSymbolFallbackFamily('◆', 'Arial')).toBe('Cambria Math');
		expect(wordSymbolFallbackFamily('⇒', 'Unistra A', { familyClass: 'auto' })).toBe(
			'Cambria Math',
		);
		expect(wordSymbolFallbackFamily('♦', 'Calibri')).toBe('Segoe UI Symbol');
		expect(wordSymbolFallbackFamily('☺', 'Arial')).toBeUndefined();
		expect(wordSymbolFallbackFamily('✓', 'Calibri')).toBe('Segoe UI Symbol');
		expect(wordSymbolFallbackFamily('→', 'Calibri')).toBeUndefined();
		expect(wordSymbolFallbackFamily('①', 'Times New Roman')).toBe('Cambria Math');
		expect(wordSymbolFallbackFamily('⑴', 'Calibri')).toBe('MS Gothic');
		expect(wordSymbolFallbackFamily('⬀', 'Calibri')).toBe('Segoe UI Symbol');
		// Word 16.0.20625 (the per-font probe, word-symbol-fallback-probe.test.ts): "⌫", which
		// only Segoe UI Symbol has, is drawn in it whatever the base font.
		expect(wordSymbolFallbackFamily('⌫', 'Calibri')).toBe('Segoe UI Symbol');
		expect(wordSymbolFallbackFamily('⌫', 'Courier New')).toBe('Segoe UI Symbol');
		expect(wordSymbolFallbackFamily('☒', 'Courier New')).toBe('Segoe UI Symbol');
		// Beside a serif or monospaced font Word draws these in Yu Gothic or MS Mincho, not modelled.
		expect(wordSymbolFallbackFamily('⑴', 'Times New Roman')).toBeUndefined();
		expect(wordSymbolFallbackFamily('━', 'Courier New')).toBeUndefined();
		expect(wordSymbolFallbackFamily('━', 'Arial')).toBe('MS Gothic');
		expect(wordSymbolFallbackFamily('☐', 'Cambria')).toBe('Segoe UI Symbol');
		expect(wordSymbolFallbackFamily('é', 'Calibri')).toBeUndefined();
	});

	it('lays the line out on the face that draws the symbol', async () => {
		const [arrow, shape, check, mixed] = await lines([
			paragraph(run('⇒', 'Calibri')),
			paragraph(run('■ ', 'Calibri')),
			paragraph(run('✓', 'Arial')),
			paragraph(run('H⇒', 'Calibri')),
		]);
		expect(arrow).toEqual({ height: 84.4, fonts: ['⇒|Cambria Math'] });
		expect(shape).toEqual({ height: 82.7, fonts: ['■|Arial'] });
		expect(check).toEqual({ height: 95.8, fonts: ['✓|Segoe UI Symbol'] });
		expect(mixed!.height).toBe(88);
		expect(mixed!.fonts).toEqual(['H|Calibri', '⇒|Cambria Math']);
	});

	it('draws an emoji in Segoe UI Emoji and lays its line out on that face (R-emoji-ligne)', async () => {
		const [face, check, heart, text, explicit] = await lines([
			paragraph(run('Hxg \u{1F600} visage', 'Calibri')),
			paragraph(run('Hxg \u2705 coche', 'Arial')),
			paragraph(run('\u2764\uFE0F', 'Times New Roman')),
			paragraph(run('\u263A\uFE0E', 'Arial')),
			paragraph(run('\u{1F600}', 'Segoe UI Symbol')),
		]);
		expect(face!.fonts).toEqual(['Hxg|Calibri', '\u{1F600}|Segoe UI Emoji', 'visage|Calibri']);
		expect(face!.height).toBe(95.8);
		expect(check!.fonts).toEqual(['Hxg|Arial', '\u2705|Segoe UI Emoji', 'coche|Arial']);
		expect(heart!.fonts).toEqual(['\u2764\uFE0F|Segoe UI Emoji']);
		// Text presentation asked for: the run's font, which has the character.
		expect(text!.fonts).toEqual(['\u263A\uFE0E|Arial']);
		expect(explicit!.fonts).toEqual(['\u{1F600}|Segoe UI Symbol']);
	});

	it('leaves the characters of a symbol font run in that font (#430)', async () => {
		// Word draws an emoji in Wingdings as its glyph 0 box and U+2B9A as its U+F09A glyph.
		const [emoji, arrow, symbol] = await lines([
			paragraph(run('\u{1F4C2}\u2705', 'Wingdings')),
			paragraph(run('\u2B9A\u2612', 'Wingdings')),
			paragraph(run('\u{1F600}', 'Symbol')),
		]);
		expect(emoji!.fonts).toEqual(['\u{1F4C2}\u2705|Wingdings']);
		expect(arrow!.fonts).toEqual(['\u2B9A\u2612|Wingdings']);
		expect(symbol!.fonts).toEqual(['\u{1F600}|Symbol']);
	});

	it('gives a list label the face of the symbol it draws (M-143)', async () => {
		const [titled] = await lines([paragraph(run('Hx', 'Arial'), true)]);
		expect(titled!.fonts[0]).toBe('⇒|Cambria Math');
		// The label keeps the text's descent (#998): Arial's, not Cambria Math's.
		expect(titled!.height).toBe(84);
	});
});
