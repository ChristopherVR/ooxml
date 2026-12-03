// A run's `w:hAnsi` font is kept apart from its `w:ascii` font when they differ (#448).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, resolveRunFormatting, saveDocx } from './index';
import { parseRunProperties } from './run-properties';
import { parseXml, WORD_NS } from './xml';
import { expectParagraph } from './test-support/access';

const properties = (fonts: string) =>
	parseRunProperties(parseXml(`<w:rPr xmlns:w="${WORD_NS}">${fonts}</w:rPr>`).documentElement);

describe('run font slots', () => {
	it('keeps inherited Latin theme slots when a run names only the complex-script theme', () => {
		const docDefaults = properties(
			'<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>',
		);
		const run = properties('<w:rFonts w:cstheme="majorBidi"/>');
		const resolved = resolveRunFormatting(
			{ text: 'Example', ...run },
			{ runCatalog: { docDefaults, styles: {}, warnings: [] } },
		);
		expect(resolved.fontTheme).toEqual({ ascii: 'minor', hAnsi: 'minor', cs: 'major' });
		expect(docDefaults.fontTheme).toEqual({ ascii: 'minor', hAnsi: 'minor', cs: 'minor' });
	});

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
});
