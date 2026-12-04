// A `w:sym` code with no glyph in its font is drawn as the font's missing-glyph box (issue #425).
import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer, type TextMeasurer } from '../layout/index';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { exportDocxPdf } from './export-pdf';
import { createFontFileMeasurer } from './font-measurer';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

async function rawPdf(
	body: string,
	fonts: { family: string; data: Uint8Array }[],
): Promise<string> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return Buffer.from(
		(await exportDocxPdf(model, { measurer: createFakeMeasurer(), fonts })).bytes,
	).toString('latin1');
}

async function content(
	body: string,
	fonts: { family: string; data: Uint8Array }[] = [],
	measurer: TextMeasurer = createFakeMeasurer(),
) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, { measurer, fonts });
	return streamsOf(bytes);
}

/** The PDF's content streams, inflated (pictures and font files left out). */
function streamsOf(bytes: Uint8Array) {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (/\/Filter \/FlateDecode/.test(match[1]!) && !/\/Subtype \/Image|\/Length1/.test(match[1]!))
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return streams.join('\n');
}

const paragraph = (char: string, font = 'Symbol') =>
	`<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="32"/></w:rPr><w:sym w:font="${font}" w:char="${char}"/></w:r><w:r><w:t xml:space="preserve">  Option one</w:t></w:r></w:p>`;

it('keeps the original Unicode for each missing glyph in standard-font text', async () => {
	const pdf = await content('<w:p><w:r><w:t>INSPECŢIA</w:t></w:r></w:p>');
	expect(pdf).toMatch(
		/\(INSPEC\) Tj \/Span <<\/ActualText <FEFF0162>>> BDC \(\?\) Tj EMC \(IA\) Tj ET/i,
	);
});

// A measurer that gives a missing-glyph box the advance Word's layout gives it.
const boxAdvance = (em: number): TextMeasurer => {
	const fake = createFakeMeasurer();
	return {
		...fake,
		widthOf: (text, font) => (text === '' ? font.sizePx * em : fake.widthOf(text, font)),
	};
};

describe('PDF export of a symbol code without a glyph', () => {
	it('draws the glyph 0 box Word draws for Symbol, without the font file', async () => {
		// Word 16 at 16 pt: glyph 0 of Symbol, an outer rectangle 1024 x 1280 and a wall of 32 units
		// (of 2048 per em), 103 units from the origin, on an advance of 1229 units.
		const pdf = await content(paragraph('F07F'), [], boxAdvance(1229 / 2048));
		const px = 16 / 0.75;
		const [, x, y, w, h, x2, , w2, h2] =
			/([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+) re\n([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+) re\nf\*/
				.exec(pdf)!
				.map(Number) as number[];
		expect(w).toBeCloseTo((1024 / 2048) * px, 2);
		expect(h).toBeCloseTo((1280 / 2048) * px, 2);
		expect(x2! - x!).toBeCloseTo((32 / 2048) * px, 2);
		expect(w2).toBeCloseTo(w! - (64 / 2048) * px, 2);
		expect(h2).toBeCloseTo(h! - (64 / 2048) * px, 2);
		// The line starts where Word writes its column at a 1 inch margin: 72.024 pt.
		expect(x! - 72.024 / 0.75).toBeCloseTo((103 / 2048) * px, 2);
		expect(y).toBeGreaterThan(0);
	});

	it("draws Wingdings' own box for 0x7F", async () => {
		const pdf = await content(paragraph('F07F', 'Wingdings'), [], boxAdvance(0.5));
		const px = 16 / 0.75;
		const m = /([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+) re\n[^\n]* re\nf\*/.exec(pdf)!;
		expect(Number(m[3])).toBeCloseTo((768 / 2048) * px, 2);
		expect(Number(m[4])).toBeCloseTo((1480 / 2048) * px, 2);
	});

	it('draws a box for exactly the Symbol codes Word has no glyph for', async () => {
		const gaps = [0x7f, 0x80, 0x9f, 0xa0, 0xf0, 0xff];
		const present = [0x7e, 0xa1, 0xb7, 0xef, 0xfe];
		for (const code of gaps) {
			const hex = `F0${code.toString(16).toUpperCase()}`;
			expect(await content(paragraph(hex)), hex).toContain('f*');
		}
		for (const code of present) {
			const hex = `F0${code.toString(16).toUpperCase()}`;
			expect(await content(paragraph(hex)), hex).not.toContain('f*');
		}
	});

	it('draws a glyph that exists as text, with no box (control)', async () => {
		const pdf = await content(paragraph('F0B7'));
		expect(pdf).not.toContain('f*');
		expect(pdf).toContain('\xb7');
	});

	it("draws the supplied symbol font's glyph 0", async () => {
		const font = syntheticTrueType([[0xf041, 1]], 0);
		const pdf = await content(paragraph('F07F'), [{ family: 'Symbol', data: font }]);
		expect(pdf).not.toContain('f*');
		// Glyph 0 (.notdef) is written with the font under a CID of its own, which the ToUnicode map gives to the character (#447).
		expect(pdf).toMatch(/BT \/E0 [\d.]+ Tf[^\n]*\[<0001>/);
	});
});

describe('PDF export of text a font has no glyph for (#430)', () => {
	// The synthetic font: glyph 0 is 500 units wide, `A` 600, `B` 700, the space 300 (of 1000).
	const font = (family: string) => ({ family, data: syntheticTrueType() });
	const run = (family: string, text: string) =>
		`<w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
	/** The font a text object writes with, and how many glyphs it holds. */
	const textObjects = (pdf: string) =>
		[...pdf.matchAll(/BT \/(\w+) [\d.]+ Tf[^[]*\[([^\]]*)\] TJ/g)].map((match) => ({
			font: match[1]!,
			glyphs: (match[2]!.match(/<[0-9a-f]+>/g) ?? []).join('').replace(/[<>]/g, '').length / 4,
		}));

	it('draws a private-use character with the run font and keeps its word in that font', async () => {
		const pdf = await content(run('Times New Roman', 'AB AB'), [font('Times New Roman')]);
		const objects = textObjects(pdf);
		expect(objects.length).toBeGreaterThan(0);
		// Every word is written with the embedded font (/E0), none with a standard font.
		expect(objects.every(({ font }) => font === 'E0')).toBe(true);
		expect(objects.reduce((sum, { glyphs }) => sum + glyphs, 0)).toBeGreaterThanOrEqual(4);
		expect(pdf).not.toContain('(?');
	});

	it('measures the character as the advance of the font glyph 0', () => {
		// Glyph 0 is 500 units wide: "A" is 1100 units, as wide as "AB" less its 100.
		const measurer = createFontFileMeasurer([font('Times New Roman')]);
		const spec = { family: 'Times New Roman', sizePx: 100 };
		expect(measurer.widthOf('A', spec)).toBeCloseTo(110, 3);
		expect(measurer.widthOf('', spec)).toBeCloseTo(100, 3);
	});

	it('draws the box for a character beyond the BMP in Wingdings, which it has no glyph for', async () => {
		const box = await content(
			`<w:p><w:r><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/><w:sz w:val="32"/></w:rPr><w:t>\u{1F4C2}</w:t></w:r></w:p>`,
		);
		expect(box).toContain('f*');
	});

	const privateUse = String.fromCharCode(0xf028);
	const arrowhead = String.fromCharCode(0x2b9a);

	it('writes glyph 0 under a CID of its own and the glyphs after it under theirs', async () => {
		// Glyph 0 took CID 1, which the subset gives to the next glyph used: the box was drawn as
		// "A", "A" as "B", and every advance after it was the next glyph's. Now the box has CID 1
		// (a copy of glyph 0 in the subset), so "A" and "B" keep CIDs 2 and 3.
		const pdf = await content(run('Calibri', `${privateUse}AB`), [font('Calibri')]);
		const array = /BT \/E0 [\d.]+ Tf[^[]*\[([^\]]*)\] TJ/.exec(pdf)![1]!;
		expect((array.match(/<[0-9a-f]+>/g) ?? []).join('').replace(/[<>]/g, '')).toBe('000100020003');
	});

	it("draws U+2B9A in Wingdings with the font's own U+F09A glyph, Word's code for it", async () => {
		// A symbol font with glyph 1 (600 units of 1000) for U+F09A only.
		const wingdings = { family: 'Wingdings', data: syntheticTrueType([[0xf09a, 1]], 0) };
		const pdf = await content(run('Wingdings', arrowhead), [wingdings]);
		expect(pdf).toMatch(/BT \/E0 [\d.]+ Tf[^\n]*\[<0001>/);
		expect(pdf).not.toContain('(?');
	});

	it("measures a character a symbol font has no glyph for as the font's glyph 0", () => {
		const wingdings = { family: 'Wingdings', data: syntheticTrueType([[0xf041, 1]], 0) };
		const measurer = createFontFileMeasurer([wingdings]);
		// Word draws U+1F4C2 in Wingdings as the box: glyph 0, 500 units here.
		const folder = String.fromCodePoint(0x1f4c2);
		expect(measurer.widthOf(folder, { family: 'Wingdings', sizePx: 100 })).toBeCloseTo(50, 3);
	});

	it("draws the reporter's U+2B9A with the Wingdings file's U+F09A glyph", async () => {
		const file = readFileSync(
			new URL('./__fixtures__/word-symbols/missing-glyph-in-text.docx', import.meta.url),
		);
		const fonts = [
			font('Times New Roman'),
			font('Calibri'),
			{ family: 'Wingdings', data: syntheticTrueType([[0xf09a, 1]], 0) },
		];
		const { model } = await loadDocx(new Uint8Array(file));
		const pdf = streamsOf((await exportDocxPdf(model, { fonts })).bytes);
		// The synthetic text fonts have no letters, so only the Wingdings run is embedded: its U+2B9A
		// is the file's U+F09A glyph (CID 1), no longer a "?" in a standard font.
		expect(pdf).toMatch(/BT \/E0 [\d.]+ Tf[^\n]*\[<0001/);
		expect(pdf.match(/\(\?/g)).toHaveLength(2);
	});

	it('draws U+2713 in Wingdings as Word does (code F020), not as the check F0FC', async () => {
		// Word's PDF draws it with the glyph of code F020, never the picture a Unicode equivalent
		// names; the synthetic font has glyph 1 (600) for F0FC only, so the blank draws here.
		const wingdings = { family: 'Wingdings', data: syntheticTrueType([[0xf0fc, 1]], 0) };
		const pdf = await rawPdf(run('Wingdings', String.fromCharCode(0x2713)), [wingdings]);
		// The glyph of F020 (a space, 300 here), not the check (600) its Unicode equivalent names.
		expect(pdf).toContain('/W [0 [500 300]]');
		const check = await rawPdf(run('Wingdings', String.fromCharCode(0xf0fc)), [wingdings]);
		expect(check).toContain('/W [0 [500 600]]');
	});
});

describe('PDF export of a private-use character in a text font without its file (#430)', () => {
	const run = (family: string) =>
		`<w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/><w:sz w:val="32"/></w:rPr><w:t>&#xF028;</w:t></w:r></w:p>`;
	// A measurer that gives the character the advance Word's layout gives glyph 0 of the font.
	const advance = (em: number): TextMeasurer => {
		const fake = createFakeMeasurer();
		return {
			...fake,
			widthOf: (text, font) => (text === '' ? font.sizePx * em : fake.widthOf(text, font)),
		};
	};
	const px = 16 / 0.75;
	const box = (pdf: string) => {
		const m =
			/ActualText <FEFF([0-9a-f]{4})>>> BDC\n([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+) re\n([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+) re\nf\*\n(?:BT [^\n]*\n)?EMC/.exec(
				pdf,
			)!;
		return m && { char: m[1], x: +m[2]!, y: +m[3]!, w: +m[4]!, h: +m[5]!, wall: +m[6]! - +m[2]! };
	};

	it("draws Times New Roman's glyph 0 box, not a question mark", async () => {
		const pdf = await content(run('Times New Roman'), [], advance(0.7783));
		const b = box(pdf)!;
		expect(b.char).toBe('f028');
		expect(b.w).toBeCloseTo(0.4983 * px, 2);
		expect(b.h).toBeCloseTo(0.625 * px, 2);
		expect(b.wall).toBeCloseTo(0.015 * px, 2);
		expect(pdf).not.toContain('(?)');
	});

	it("draws Calibri's own box and a generic one for a font that is not measured", async () => {
		const calibri = box(await content(run('Calibri'), [], advance(0.5067)))!;
		expect(calibri.w).toBeCloseTo(0.4633 * px, 2);
		expect(calibri.h).toBeCloseTo(0.6315 * px, 2);
		const other = box(await content(run('Helvetica'), [], advance(0.75)))!;
		expect(other.w).toBeCloseTo(0.5 * px, 2);
	});

	it('draws the box of the face Word puts in place of a font it does not know (#734)', async () => {
		// Word 16 draws an unknown font the font table does not list with Cambria, and draws its
		// private-use codes as Cambria's glyph 0, question mark included.
		const pdf = await content(run('Some Unknown Face'), [], advance(0.6583));
		const unknown = box(pdf)!;
		expect(unknown.w).toBeCloseTo(0.4717 * px, 2);
		expect(unknown.h).toBeCloseTo(0.6665 * px, 2);
		expect(pdf).toContain('(?) Tj');
	});

	it('keeps the character in the font when the font file is supplied (no box)', async () => {
		const pdf = await content(run('Times New Roman'), [
			{ family: 'Times New Roman', data: syntheticTrueType() },
		]);
		expect(pdf).not.toContain('f*');
	});

	// Word 16 draws a question mark inside the box of Calibri, Cambria and Aptos. Without the font,
	// Helvetica's is drawn to its measured ink (em, from the glyph's origin: left, right, bottom,
	// top, from the soft mask of Word's PDF of U+E000 at 72 pt), inside the same marked span.
	const mark = (pdf: string) => {
		const m =
			/ActualText <FEFF[0-9a-f]{4}>>> BDC\n[^\n]*re\n[^\n]*re\nf\*\nBT \/F\d+ ([\d.]+) Tf 1 0 0 -1 ([\d.]+) ([\d.]+) Tm 0 Tc 0 Tw ([\d.]+) Tz \(\?\) Tj ET 100 Tz\nEMC/.exec(
				pdf,
			);
		if (!m) return undefined;
		const [size, x, y, tz] = [+m[1]!, +m[2]!, +m[3]!, +m[4]! / 100];
		// Helvetica's question mark spans 56..492 across and 0..727 up, per 1000 of its size.
		return {
			left: x + 0.056 * size * tz,
			right: x + 0.492 * size * tz,
			bottom: y,
			top: y - 0.727 * size,
		};
	};
	it.each([
		['Calibri', 0.5067, 0.0217, [0.1383, 0.375, 0.0964, 0.5381]],
		['Cambria', 0.6583, 0.0933, [0.1967, 0.4517, 0.1047, 0.5581]],
		['Aptos', 0.4717, 0, [0.095, 0.375, 0.1797, 0.6231]],
	] as const)(
		"draws %s's question mark inside its box where Word has it",
		async (family, adv, boxLeft, ink) => {
			const pdf = await content(run(family), [], advance(adv));
			const b = box(pdf)!;
			const q = mark(pdf)!;
			const cell = b.x - boxLeft * px;
			const baseline =
				b.y + b.h + (({ Aptos: 0.0713 } as Record<string, number>)[family] ?? 0) * px;
			const em = (v: number) => v / px;
			expect(em(q.left - cell)).toBeCloseTo(ink[0], 2);
			expect(em(q.right - cell)).toBeCloseTo(ink[1], 2);
			expect(em(baseline - q.bottom)).toBeCloseTo(ink[2], 2);
			expect(em(baseline - q.top)).toBeCloseTo(ink[3], 2);
			expect(pdf).toContain('(?) Tj');
		},
	);

	it('draws no question mark in the box of Arial, Times New Roman or a font in their place', async () => {
		for (const family of ['Arial', 'Times New Roman', 'Helvetica'])
			expect(mark(await content(run(family), [], advance(0.75)))).toBeUndefined();
	});
});
