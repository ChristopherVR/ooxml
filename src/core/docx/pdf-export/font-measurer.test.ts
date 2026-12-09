import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseTrueType } from '../../text/index';
import { pairKerning } from '../../text/truetype/kerning';
import { parseFontTable } from '../font-table';
import { cssFontStack } from '../layout/fonts';
import { DocxPdfFontFiles } from './font-files';
import { createEstimatedMeasurer, createFontFileMeasurer } from './font-measurer';

it('measures dotted Angsana New form fields without supplying the font file', () => {
	const estimate = createEstimatedMeasurer();
	const font = { family: 'Angsana New', sizePx: 17.28 };
	// Word's Thai corpus form fits 87 dots inside one narrow signature cell.
	expect(estimate.widthOf('.'.repeat(87), font)).toBeCloseTo((87 * 676 * font.sizePx) / 4096, 5);
	expect(estimate.widthOf('ก่', font)).toBeCloseTo(estimate.widthOf('ก', font), 5);
});

const font = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/fonts/${name}.subset.ttf`, import.meta.url)));
const px = (pt: number) => (pt * 96) / 72;
/** Latin subsets of the free fonts (`__fixtures__/fonts`, see its README). */
const referenceFonts = () => [
	{ family: 'Carlito', data: font('FixtureMetricSans-Regular') },
	{ family: 'Liberation Sans', data: font('LiberationSans-Regular') },
	{ family: 'Liberation Sans', bold: true, data: font('LiberationSans-Bold') },
	{ family: 'Liberation Serif', data: font('LiberationSerif-Regular') },
	{ family: 'Noto Serif', data: font('NotoSerif-Regular') },
];

describe('createFontFileMeasurer', () => {
	const measurer = createFontFileMeasurer(referenceFonts());

	it('gives the single line heights Word 16 lays these fonts out on', () => {
		// Measured in Word's PDFs: Carlito 11 pt and Noto Serif 11 pt at w:line="259" advance
		// 14.49 and 16.14 pt; Liberation Sans 10 pt single 11.5 pt (Windows metrics plus the hhea
		// gap they leave out; Noto Serif sets USE_TYPO_METRICS).
		const em = (family: string) => measurer.lineHeightOf({ family, sizePx: 100 }) / 100;
		expect(em('Carlito')).toBeCloseTo(2500 / 2048, 6);
		expect(em('Liberation Sans')).toBeCloseTo(2355 / 2048, 6);
		expect(em('Liberation Serif')).toBeCloseTo(2355 / 2048, 6);
		expect(em('Noto Serif')).toBeCloseTo(1.362, 6);
	});

	it('sums the advance widths, and kerns only where Word does', () => {
		const spec = { family: 'Liberation Sans', sizePx: px(20) };
		const plain = measurer.widthOf('AVATAR To', spec);
		const parsed = parseTrueType(font('LiberationSans-Regular'))!;
		const advances = [...'AVATAR To'].reduce(
			(sum, char) => sum + parsed.advance(parsed.glyphFor(char.codePointAt(0)!)),
			0,
		);
		expect(plain).toBeCloseTo((advances / parsed.unitsPerEm) * spec.sizePx, 6);
		expect(measurer.widthOf('AVATAR To', { ...spec, kerning: 'none' })).toBe(plain);
		expect(measurer.widthOf('AVATAR To', { ...spec, kerning: 'normal' })).toBeLessThan(plain - 1);
	});

	it('resolves a family through the substitution table and records it', () => {
		const fresh = createFontFileMeasurer(referenceFonts());
		const calibri = fresh.widthOf('Hello world', { family: 'Calibri', sizePx: 20 });
		expect(calibri).toBe(fresh.widthOf('Hello world', { family: 'Carlito', sizePx: 20 }));
		expect(fresh.families.get('Calibri')).toEqual({ family: 'Carlito', source: 'substitute' });
		fresh.widthOf('x', { family: 'Nowhere', sizePx: 20 });
		expect(fresh.families.get('Nowhere')).toBeUndefined();
		expect(fresh.families.has('Nowhere')).toBe(true);
	});

	it('uses the Calibri line metrics when Word substitutes for a missing NexusSansOT font', () => {
		const fonts = [
			...referenceFonts(),
			{ family: 'Calibri', data: font('FixtureMetricSans-Regular') },
			{ family: 'Arial', data: font('LiberationSans-Regular') },
		];
		const spec = {
			family: 'NexusSansOT',
			sizePx: px(11),
			bold: true,
			fallback: { panose: '020B0504030101020102' },
		};
		const measure = createFontFileMeasurer(fonts);
		expect(measure.lineHeightOf(spec)).toBe(measure.lineHeightOf({ ...spec, family: 'Calibri' }));
		expect(measure.families.get(spec.family)).toEqual({ family: 'Calibri', source: 'substitute' });
	});

	it("draws a font nobody has with Word's default for its font table class", () => {
		// Word 16 draws an unknown font with Calibri unless the font table classes it as roman (or
		// does not list it), whatever its PANOSE or pitch says; then with Cambria.
		const table = parseFontTable(
			`<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:font w:name="Fixture Text OT"><w:panose1 w:val="02000806040000020004"/><w:charset w:val="00"/><w:family w:val="modern"/><w:notTrueType/><w:pitch w:val="variable"/></w:font>
				<w:font w:name="Fixture Mono"><w:charset w:val="00"/><w:family w:val="modern"/><w:pitch w:val="fixed"/></w:font>
				<w:font w:name="Fixture Book"><w:panose1 w:val="020B0604020202020204"/><w:charset w:val="00"/><w:family w:val="roman"/><w:pitch w:val="variable"/></w:font>
				<w:font w:name="Fixture Dings"><w:charset w:val="02"/><w:family w:val="auto"/><w:pitch w:val="variable"/></w:font>
			</w:fonts>`,
		);
		const files = new DocxPdfFontFiles([
			...referenceFonts(),
			{ family: 'Times New Roman', data: font('LiberationSerif-Regular') },
			{ family: 'Arial', data: font('LiberationSans-Regular') },
			{ family: 'Courier New', data: font('LiberationSans-Regular') },
			{ family: 'Caladea', data: font('NotoSerif-Regular') },
		]);
		const match = (family: string) => files.match(family, table.get(family.toLowerCase()));
		const substitute = (family: string) => ({ family, source: 'substitute' });
		expect(match('Fixture Text OT')).toEqual(substitute('Carlito'));
		expect(match('Fixture Mono')).toEqual(substitute('Carlito'));
		expect(match('Fixture Book')).toEqual(substitute('Caladea'));
		expect(match('Fixture Unlisted')).toEqual(substitute('Caladea'));
		// A symbol font keeps the symbol path, and a known name keeps its own substitute, also
		// when it only starts the name.
		expect(match('Fixture Dings')).toBeUndefined();
		expect(match('Symbol')).toBeUndefined();
		expect(match('Wingdings')).toBeUndefined();
		// A font only named like a symbol font is drawn like any other unknown font (#734): Word 16
		// draws ZapfDingbats and Monotype Sorts with Cambria, unlisted, and Calibri for charset 00.
		expect(match('ZapfDingbats')).toEqual(substitute('Caladea'));
		expect(match('Monotype Sorts')).toEqual(substitute('Caladea'));
		expect(match('Helvetica')).toEqual(substitute('Liberation Sans'));
		expect(match('Helvetica 55 Roman')).toEqual(substitute('Liberation Sans'));
	});

	it('resolves a semicolon-delimited East Asian font alias before its fallback', () => {
		const family = 'ＭＳ 明朝;MS Mincho';
		const data = font('LiberationSerif-Regular');
		const measure = createFontFileMeasurer([{ family: 'Yu Gothic', data }]);
		expect(measure.files.match(family)).toEqual({ family: 'Yu Gothic', source: 'substitute' });
		expect(measure.lineHeightOf({ family, sizePx: 20 })).toBe(
			measure.lineHeightOf({ family: 'Yu Gothic', sizePx: 20 }),
		);

		const withRequested = createFontFileMeasurer([
			{ family: 'Yu Gothic', data },
			{ family: 'MS Mincho', data },
		]);
		expect(withRequested.files.match(family)).toEqual({ family: 'MS Mincho', source: 'supplied' });
	});

	it('draws a Latin semicolon family name as one name, like Word (2454)', () => {
		// Word 16 (R-police-pv, R-police-pv-2): LibreOffice's "Univers;Arial" is a font Word neither has nor knows,
		// even with Univers and Arial at hand; only a first name Word aliases is honoured.
		const data = font('LiberationSerif-Regular');
		const files = new DocxPdfFontFiles(
			['Univers', 'Arial', 'Tahoma', 'Caladea', 'Times New Roman', 'Segoe UI'].map((family) => ({
				family,
				data,
			})),
		);
		const substitute = (family: string) => ({ family, source: 'substitute' });
		expect(files.match('Univers;Arial')).toEqual(substitute('Caladea'));
		expect(files.match('Tahoma;Arial')).toEqual(substitute('Caladea'));
		expect(files.match('Helvetica;Arial')).toEqual(substitute('Arial'));
		expect(files.match('Liberation Sans;Arial')).toEqual(substitute('Arial'));
		expect(files.match('CG Times;Times New Roman')).toEqual(substitute('Times New Roman'));
		expect(files.match('Lucida Grande;Arial')).toEqual(substitute('Segoe UI'));
		expect(files.match('Calibri;Arial')).toEqual(substitute('Caladea'));
		expect(files.match('Times-Roman;Times New Roman')).toEqual(substitute('Times New Roman'));
		expect(files.match('Univers')).toEqual({ family: 'Univers', source: 'supplied' });
		expect(cssFontStack('Univers;Arial')).toContain('"Cambria", "Caladea"');
		expect(cssFontStack('Lucida Grande;Arial')).toContain('"Segoe UI"');
	});

	it('keeps Word’s line height and baseline when a legacy East Asian glyph uses a substitute', () => {
		const authored = { family: 'MS Gothic', sizePx: px(10) };
		const fallback = { ...authored, family: 'Carlito', authoredFamily: 'MS Gothic' };
		for (const spec of [authored, fallback]) {
			expect(measurer.lineHeightOf(spec)).toBeCloseTo((332 / 256) * spec.sizePx, 8);
			expect(measurer.ascentOf?.(spec)).toBeCloseTo((258 / 256) * spec.sizePx, 8);
		}
	});

	it('estimates a family with no file from the Office advance tables', () => {
		const estimate = createEstimatedMeasurer();
		const fresh = createFontFileMeasurer([]);
		expect(fresh.widthOf('Hello', { family: 'Arial', sizePx: 20 })).toBe(
			estimate.widthOf('Hello', { family: 'Arial', sizePx: 20 }),
		);
		expect(estimate.widthOf('Hello', { family: 'Arial', sizePx: 20 })).toBeCloseTo(
			((722 + 556 + 222 + 222 + 556) / 1000) * 20,
			1,
		);
	});

	it('keeps the measured advances of a word with letters outside printable ASCII', () => {
		const estimate = createEstimatedMeasurer();
		const arial = { family: 'Arial', sizePx: 20 };
		const width = (text: string) => estimate.widthOf(text, arial);
		// Accented Latin letters advance as their base letters, the ASCII ones keep theirs.
		expect(width('h\u00e5ndh\u00e6velse')).toBeCloseTo(
			width('handh') + width('\u00e6') + width('velse'),
			6,
		);
		expect(width('\u00d6ffentlichkeit')).toBeCloseTo(width('Offentlichkeit'), 6);
		expect(width('\u0218i')).toBeCloseTo(width('Si'), 6);
		// Typographic quotes, en dashes and no-break spaces take the nearest ASCII advance.
		expect(width('don\u2019t')).toBeCloseTo(width('don,t'), 6);
		expect(width('\u201cA\u201d')).toBeCloseTo(width('"A"'), 6);
		expect(width('1\u20132')).toBeCloseTo(width('102'), 6);
		expect(width('a\u00a0b')).toBeCloseTo(width('a b'), 6);
		// Cyrillic and Greek letters drawn like Latin ones share their advances; other Cyrillic
		// letters take an n, or an N when they are capitals.
		expect(width('\u0421\u043e\u0441\u043d\u0430')).toBeCloseTo(width('Cocna'), 6);
		expect(width('\u0391\u0392\u039f\u03bf')).toBeCloseTo(width('ABOo'), 6);
		expect(width('\u0416\u0434')).toBeCloseTo(width('Nn'), 6);
		// Characters with no stand-in keep the formula's estimate.
		expect(width('\u00e6')).toBeCloseTo(0.6 * 20, 6);
	});

	it('gives Office fonts the line height and ascent Word lays them out on', () => {
		const estimate = createEstimatedMeasurer();
		const em = (family: string) => ({
			height: estimate.lineHeightOf({ family, sizePx: 100 }) / 100,
			ascent: (estimate.ascentOf?.({ family, sizePx: 100 }) ?? 0) / 100,
		});
		// The leading the hhea line gap adds past the Windows metrics goes above the ascent, as for
		// the Liberation files above (Word: Arial 10 pt single lines advance 11.5 pt).
		expect(em('Arial').height).toBeCloseTo(2355 / 2048, 3);
		expect(em('Arial').ascent).toBeCloseTo((1854 + 67) / 2048, 3);
		expect(em('Times New Roman').height).toBeCloseTo(2355 / 2048, 3);
		// Calibri's Windows metrics already hold its gap.
		expect(em('Calibri').height).toBeCloseTo(2500 / 2048, 3);
		expect(em('Calibri').ascent).toBeCloseTo(1950 / 2048, 3);
	});

	it('estimates fullwidth and halfwidth East Asian glyphs at their nominal advances', () => {
		const estimate = createEstimatedMeasurer();
		const font = { family: 'Uninstalled', sizePx: 20, bold: true };
		expect(estimate.widthOf('漢Ａ𠀀', font)).toBeCloseTo(60);
		expect(estimate.widthOf('ｶﾅ', font)).toBeCloseTo(20);
	});

	it('uses full and half em estimates for East Asian forms without a matching font', () => {
		const estimate = createFontFileMeasurer([]);
		const spec = { family: 'Uninstalled', sizePx: 20, bold: true };
		expect(estimate.widthOf('漢Ａ𠀀￥', spec)).toBe(80);
		expect(estimate.widthOf('ｶﾅ', spec)).toBe(20);
	});
});

describe('pairKerning', () => {
	it('reads GPOS pair adjustments', () => {
		const parsed = parseTrueType(font('LiberationSans-Regular'))!;
		const kern = pairKerning(parsed)!;
		const glyph = (char: string) => parsed.glyphFor(char.codePointAt(0)!);
		expect(kern(glyph('A'), glyph('V'))).toBeLessThan(0);
		expect(kern(glyph('T'), glyph('o'))).toBeLessThan(0);
		expect(kern(glyph('o'), glyph('o'))).toBe(0);
	});
});
