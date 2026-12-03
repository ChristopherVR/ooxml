// A run's `w:hAnsi` font is kept apart from its `w:ascii` font when they differ (#448).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, resolveRunFormatting, saveDocx } from './index';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';
import { parseRunProperties } from './run-properties';
import { parseXml, WORD_NS } from './xml';
import { expectParagraph } from './test-support/access';

const properties = (fonts: string) =>
	parseRunProperties(parseXml(`<w:rPr xmlns:w="${WORD_NS}">${fonts}</w:rPr>`).documentElement);

describe('run font slots', () => {
	it('reads a hAnsi font that differs from the ascii one', () => {
		expect(properties('<w:rFonts w:ascii="Times New Roman" w:hAnsi="Cambria"/>')).toMatchObject({
			fontFamily: 'Times New Roman',
			fontFamilyHAnsi: 'Cambria',
		});
	});

	it('keeps one font when ascii and hAnsi agree', () => {
		expect(
			properties('<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>').fontFamilyHAnsi,
		).toBeUndefined();
	});

	it('writes the hAnsi font back', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Cambria"/></w:rPr><w:t>a</w:t></w:r></w:p></w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const run = expectParagraph(model.blocks[0]).runs[0]!;
		run.fontFamilyHAnsi = 'Georgia';
		run.fontFamily = 'Verdana';
		const saved = await JSZip.loadAsync(await saveDocx(model));
		const xml = await saved.file('word/document.xml')!.async('string');
		expect(xml).toMatch(
			/w:ascii="Verdana"[^>]*w:hAnsi="Georgia"|w:hAnsi="Georgia"[^>]*w:ascii="Verdana"/,
		);
	});

	it('uses the document’s supplemental font for a theme token targeting another script', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body><w:p><w:r><w:rPr><w:rFonts w:asciiTheme="majorBidi" w:hAnsiTheme="majorEastAsia"/></w:rPr><w:t>Aé</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		zip.file(
			'word/settings.xml',
			`<w:settings xmlns:w="${WORD_NS}"><w:themeFontLang w:bidi="ar-SA" w:eastAsia="ja-JP"/></w:settings>`,
		);
		zip.file(
			'word/theme/theme1.xml',
			'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="Fixture"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface="Verdana"/><a:cs typeface="Georgia"/><a:font script="Arab" typeface="Times New Roman"/><a:font script="Jpan" typeface="Courier New"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>',
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		const block = pages[0]?.columns[0]?.blocks[0];
		expect(block?.kind === 'paragraph' && block.lines[0]?.fragments).toMatchObject([
			{ text: 'A', fontFamily: 'Times New Roman' },
			{ text: 'é', fontFamily: 'Courier New' },
		]);

		const run = expectParagraph(model.blocks[0]).runs[0]!;
		run.fontTheme = { ascii: 'minorBidi', hAnsi: 'majorEastAsia' };
		const { model: loaded } = await loadDocx(await saveDocx(model));
		expect(expectParagraph(loaded.blocks[0]).runs[0]?.fontTheme).toEqual(run.fontTheme);
		expect(loaded.theme?.fontScripts).toEqual({ cs: 'Arab', eastAsia: 'Jpan' });
	});

	it.each([
		['ar-SA', 'Arial'],
		['he-IL', 'Times New Roman'],
		['en-US', 'Calibri'],
	])(
		'resolves a complex-script theme face for %s and keeps direct overrides',
		async (language, face) => {
			const zip = new JSZip();
			const run = (text: string, fonts: string) =>
				`<w:r><w:rPr><w:rFonts ${fonts}/><w:rtl/></w:rPr><w:t>${text}</w:t></w:r>`;
			const body =
				run('ا', 'w:cstheme="minorBidi"') +
				run('ب', 'w:cstheme="minorBidi" w:cs="Tahoma"') +
				run('ج', 'w:cs="Tahoma"') +
				run('د', 'w:cstheme="minorHAnsi"') +
				run('ه', 'w:cstheme="minorEastAsia"');
			zip.file(
				'word/document.xml',
				`<w:document xmlns:w="${WORD_NS}"><w:body><w:p>${body}</w:p><w:sectPr/></w:body></w:document>`,
			);
			zip.file(
				'word/styles.xml',
				`<w:styles xmlns:w="${WORD_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:cstheme="minorBidi"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`,
			);
			zip.file(
				'word/settings.xml',
				`<w:settings xmlns:w="${WORD_NS}"><w:themeFontLang w:bidi="${language}" w:eastAsia="ja-JP"/></w:settings>`,
			);
			zip.file(
				'word/theme/theme1.xml',
				'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme><a:minorFont><a:latin typeface="Calibri"/><a:cs typeface="Tahoma"/><a:font script="Arab" typeface="Arial"/><a:font script="Hebr" typeface="Times New Roman"/><a:font script="Jpan" typeface="Verdana"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>',
			);
			const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
			const { pages } = layoutDocumentModel(model, createFakeMeasurer());
			const block = pages[0]?.columns[0]?.blocks[0];
			const fragments = block?.kind === 'paragraph' ? block.lines[0]?.fragments : [];
			expect(fragments?.map(({ text, fontFamily }) => [text, fontFamily])).toEqual([
				['ه', 'Verdana'],
				['د', 'Calibri'],
				['ج', 'Tahoma'],
				['ب', face],
				['ا', face],
			]);
		},
	);
});

describe('an ASCII font alone leaves the hAnsi font inherited', () => {
	it('is told apart from a run whose ascii and hAnsi fonts agree', () => {
		expect(properties('<w:rFonts w:ascii="Arial"/>').fontHAnsiInherited).toBe(true);
		expect(properties('<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>').fontHAnsiInherited).toBe(
			undefined,
		);
	});

	it('keeps the inherited hAnsi theme font and replaces only the ascii one', () => {
		const resolved = resolveRunFormatting(
			{ text: 'a', fontFamily: 'Times New Roman', fontHAnsiInherited: true },
			{
				runCatalog: {
					docDefaults: { fontTheme: { ascii: 'minor', hAnsi: 'minor' } },
					styles: [],
				},
			} as unknown as Parameters<typeof resolveRunFormatting>[1],
		);
		// The ascii theme font is replaced; the hAnsi one is kept apart for the hAnsi range.
		expect(resolved.fontTheme).toBeUndefined();
		expect(resolved.fontHAnsiTheme).toBe('minor');
	});

	it('drops the inherited hAnsi font when the run names both', () => {
		const resolved = resolveRunFormatting({ text: 'a', fontFamily: 'Times New Roman' }, {
			runCatalog: { docDefaults: { fontTheme: { ascii: 'minor', hAnsi: 'minor' } }, styles: [] },
		} as unknown as Parameters<typeof resolveRunFormatting>[1]);
		expect(resolved.fontTheme).toBeUndefined();
	});

	it('keeps the inherited ASCII theme when only the hAnsi theme changes', () => {
		const resolved = resolveRunFormatting(
			{ text: 'Aé', fontTheme: { hAnsi: 'majorBidi' } },
			{
				runCatalog: {
					docDefaults: { fontTheme: { ascii: 'minor', hAnsi: 'minor' } },
					styles: {},
					warnings: [],
				},
			},
		);
		expect(resolved.fontTheme).toEqual({ ascii: 'minor', hAnsi: 'majorBidi' });
	});
});
