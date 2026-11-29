// A run's `w:hAnsi` font is kept apart from its `w:ascii` font when they differ (#448).
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, saveDocx } from './index';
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
});
