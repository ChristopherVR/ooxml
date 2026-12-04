// A symbol font the machine lacks, and the text of a symbol font's pictures (#734). Measured in
// Word 16's PDFs of generated documents at 72 pt and of every code F021..F0FF of the symbol fonts.
import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { exportDocxPdf } from './export-pdf';
import { wordPdfSymbolUnicode } from './pdf-symbol-unicode';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** The page content and each embedded font's ToUnicode map (`cid -> code`) of an export. */
async function exported(
	body: string,
	fonts: { family: string; data: Uint8Array }[] = [],
	fontTable = '',
) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	if (fontTable) zip.file('word/fontTable.xml', `<w:fonts xmlns:w="${W}">${fontTable}</w:fonts>`);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, { measurer: createFakeMeasurer(), fonts });
	const raw = Buffer.from(bytes).toString('latin1');
	const streams = new Map<string, string>();
	for (const match of raw.matchAll(/(\d+) 0 obj\n<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[2]!)?.[1]);
		if (/\/FlateDecode/.test(match[2]!) && !/\/Length1|\/Subtype \/Image/.test(match[2]!))
			streams.set(match[1]!, inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	const cmaps = new Map<string, Map<string, string>>();
	for (const font of raw.matchAll(
		/\/BaseFont \/\w+\+(\w+) \/Encoding[^>]*\/ToUnicode (\d+) 0 R/g,
	)) {
		const map = new Map<string, string>();
		for (const entry of (streams.get(font[2]!) ?? '').matchAll(/<([0-9a-f]{4})> <([0-9a-f]{4})>/g))
			map.set(entry[1]!, entry[2]!);
		cmaps.set(font[1]!, map);
	}
	return { content: [...streams.values()].join('\n'), cmaps };
}

/** A check box drawn as a symbol between two letters, 72 pt. */
const checkBox = (font: string) =>
	`<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="144"/></w:rPr><w:t>A</w:t><w:sym w:font="${font}" w:char="F06F"/><w:t>B</w:t></w:r></w:p>`;

/** The outer rectangle of the first missing-glyph box: `[x, y, width, height]` in pixels. */
const box = (content: string) =>
	/([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+) re\n[^\n]* re\nf\*/.exec(content)!.slice(1).map(Number);

describe('a symbol in a font the machine lacks (#734)', () => {
	it("draws the glyph 0 of Word's stand-in face, not a question mark", async () => {
		// Word 16 draws NoSuchSymbols and ZapfDingbats with Cambria (the font table does not list
		// them): its glyph 0, with the code U+F06F as the text. Before, the export wrote `?`.
		const cambria = { family: 'Cambria', data: syntheticTrueType() };
		for (const font of ['NoSuchSymbols', 'ZapfDingbats']) {
			const { content, cmaps } = await exported(checkBox(font), [cambria]);
			expect(content, font).not.toMatch(/\(\?\) Tj/);
			expect([...(cmaps.get('Cambria')?.values() ?? [])], font).toContain('f06f');
		}
	});

	it("draws the box of Word's stand-in face without its file", async () => {
		const px = 72 / 0.75;
		// Unlisted: Cambria's box (0.6665 em high) with its question mark.
		const unlisted = await exported(checkBox('ZapfDingbats'));
		expect(box(unlisted.content)[3]).toBeCloseTo(0.6665 * px, 2);
		expect(unlisted.content).toMatch(/BT \/F\d+ [\d.]+ Tf[^\n]*\(\?\) Tj ET/);
		// Listed with a text character set: Calibri's box (0.6315 em high).
		const listed = await exported(
			checkBox('ZapfDingbats'),
			[],
			'<w:font w:name="ZapfDingbats"><w:charset w:val="00"/><w:family w:val="decorative"/></w:font>',
		);
		expect(box(listed.content)[3]).toBeCloseTo(0.6315 * px, 2);
	});
});

describe("the text of a symbol font's pictures (#734)", () => {
	it('reads a byte in Symbol as its private-use code, named as Word names it', async () => {
		// A Symbol-like font: E3 (sans-serif copyright sign), E2 (registered) and alpha.
		const symbol = {
			family: 'Symbol',
			data: syntheticTrueType(
				[
					[0xf0e3, 1],
					[0xf0e2, 2],
					[0xf061, 3],
				],
				0,
			),
		};
		const { cmaps } = await exported(
			`<w:p><w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr><w:t>&#227;&#226;a</w:t></w:r></w:p>`,
			[symbol],
		);
		// Word's PDF gives E3 the copyright sign and keeps E2 and alpha private-use; before, the
		// map gave the Latin letters ã, â and a.
		const codes = [...(cmaps.get('Symbol')?.values() ?? [])].filter((code) => code !== '0020');
		expect(codes).toEqual(['00a9', 'f0e2', 'f061']);
	});

	it("keeps Word's table, which is not the renderer's", () => {
		expect(wordPdfSymbolUnicode('Symbol', 0xe3)).toBe(0xa9);
		expect(wordPdfSymbolUnicode('Symbol', 0xf0d3)).toBe(0xa9);
		expect(wordPdfSymbolUnicode('Symbol', 0xf0b7)).toBe(0x2022);
		expect(wordPdfSymbolUnicode('Symbol', 0xf0a7)).toBe(0xf0a7);
		expect(wordPdfSymbolUnicode('Wingdings', 0x6c)).toBe(0x26ab);
		expect(wordPdfSymbolUnicode('Wingdings', 0xf0fc)).toBe(0x2713);
		expect(wordPdfSymbolUnicode('Wingdings 2', 0xf050)).toBe(0xf050);
	});
});

describe('a symbol font the machine lacks, listed with charset 02 (#734)', () => {
	/** A symbol-encoded stand-in (Windows symbol cmap) with a picture at F06F. */
	const symbolFont = (family: string) => ({
		family,
		data: syntheticTrueType([[0xf06f, 1]], 0),
	});
	const listed = (panose?: string, family = 'decorative') =>
		`<w:font w:name="ZapfDingbats">${panose ? `<w:panose1 w:val="${panose}"/>` : ''}<w:charset w:val="02"/><w:family w:val="${family}"/></w:font>`;
	const symbol = (char: string) =>
		`<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr><w:t>A</w:t><w:sym w:font="ZapfDingbats" w:char="${char}"/><w:t>B</w:t></w:r></w:p>`;
	const drawnWith = (cmaps: Map<string, Map<string, string>>) =>
		[...cmaps].filter(([, map]) => [...map.values()].includes('f06f')).map(([name]) => name);

	it('draws it with the symbol font its PANOSE selects when that file is supplied', async () => {
		// Word 16 draws ZapfDingbats' PANOSE with Wingdings 2, a byte code (006F) as F06F.
		const fonts = [symbolFont('Wingdings'), symbolFont('Wingdings 2'), symbolFont('Symbol')];
		for (const char of ['006F', 'F06F']) {
			const { cmaps } = await exported(symbol(char), fonts, listed('05020102010704020609'));
			expect(drawnWith(cmaps), char).toEqual(['Wingdings2']);
		}
		// Without a PANOSE, Wingdings, and Symbol for a roman font.
		expect(drawnWith((await exported(symbol('F06F'), fonts, listed())).cmaps)).toEqual([
			'Wingdings',
		]);
		const roman = await exported(symbol('F06F'), fonts, listed(undefined, 'roman'));
		expect(drawnWith(roman.cmaps)).toEqual(['Symbol']);
	});

	it('takes no other symbol font when the one Word picks is not supplied', async () => {
		const { cmaps } = await exported(
			symbol('F06F'),
			[symbolFont('Wingdings')],
			listed('05020102010704020609'),
		);
		expect(cmaps.has('Wingdings')).toBe(false);
	});

	it('draws it with Calibri for a PANOSE that is not a symbol font', async () => {
		const calibri = { family: 'Calibri', data: syntheticTrueType() };
		const { cmaps } = await exported(symbol('F06F'), [calibri], listed('020b0604020202020204'));
		expect(drawnWith(cmaps)).toEqual(['Calibri']);
	});
});

describe('a w:sym code below F000 in a font only named like a symbol font (#734)', () => {
	it("draws the code as the letter of Word's stand-in face", async () => {
		// Word 16 draws ZapfDingbats 006F, unlisted, as Cambria's o; before, the export read it as
		// U+F06F and drew a box.
		const cambria = { family: 'Cambria', data: syntheticTrueType([[0x6f, 1]]) };
		const sym = `<w:p><w:r><w:t>A</w:t><w:sym w:font="ZapfDingbats" w:char="006F"/></w:r></w:p>`;
		const { content, cmaps } = await exported(sym, [cambria]);
		expect([...(cmaps.get('Cambria')?.values() ?? [])]).toContain('006f');
		expect(content).not.toMatch(/ re\n[^\n]* re\nf\*/);
	});

	it('keeps the byte code of a symbol font Word has', async () => {
		const symbol = { family: 'Symbol', data: syntheticTrueType([[0xf06f, 1]], 0) };
		const sym = `<w:p><w:r><w:t>A</w:t><w:sym w:font="Symbol" w:char="006F"/></w:r></w:p>`;
		const { cmaps } = await exported(sym, [symbol]);
		expect([...(cmaps.get('Symbol')?.values() ?? [])]).toContain('f06f');
	});
});
