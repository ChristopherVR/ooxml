import { twips } from './units';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { createDocument, loadDocx, saveDocx } from './index';
import { must } from './test-support/access';

describe('new document styles', () => {
	it("gives new documents Word's modern defaults and saves them in styles.xml", async () => {
		const model = createDocument();
		expect(model.paragraphStyles?.docDefaults).toMatchObject({
			spacingAfterTwips: 160,
			lineSpacingTwips: 259,
			lineSpacingRule: 'auto',
		});
		// Word 2013+ names no face here: body text is the theme's minor font.
		expect(model.characterStyles?.docDefaults).toMatchObject({
			fontTheme: { ascii: 'minor', hAnsi: 'minor', eastAsia: 'minorHAnsi', cs: 'minor' },
			fontSize: 11,
		});
		expect(model.characterStyles?.docDefaults?.fontFamily).toBeUndefined();
		expect(Object.keys(model.paragraphStyles!.styles)).toEqual(
			expect.arrayContaining(['Normal', 'Heading1', 'Heading2', 'Heading3', 'Title', 'TOC1']),
		);
		const zip = await JSZip.loadAsync(await saveDocx(model));
		expect(await zip.file('word/styles.xml')!.async('string')).toContain('<w:docDefaults>');
		expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
			'PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"',
		);
		expect(await zip.file('word/_rels/document.xml.rels')!.async('string')).toContain(
			'Target="styles.xml"',
		);
		const reloaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(reloaded.model.paragraphStyles?.styles).toEqual(model.paragraphStyles?.styles);
	});

	it('writes changes to built-in styles in the standalone writer', async () => {
		const model = createDocument();
		must(model.paragraphStyles?.styles.Normal, 'Normal style').formatting.spacingAfterTwips =
			twips(0);
		const reloaded = await loadDocx(await saveDocx(model));
		expect(reloaded.model.paragraphStyles?.styles.Normal?.formatting.spacingAfterTwips).toBe(0);
		expect(reloaded.model.paragraphStyles?.styles.Heading1).toBeDefined();
	});
});
