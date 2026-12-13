import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { wordDocument } from './support/fixtures';
import { expect, openHome, test } from './support/suite';

test('Word lists native reference style names and saves their original stored names', async ({
	page,
}) => {
	const styles = [
		['MacroText', 'macro', 'Macro Text'],
		['TableofAuthorities', 'table of authorities', 'Table of Authorities'],
		['TableofFigures', 'table of figures', 'Table of Figures'],
		['TOAHeading', 'toa heading', 'TOA Heading'],
	] as const;
	await page.setViewportSize({ width: 1800, height: 1000 });
	const input = await wordDocument();
	const zip = await JSZip.loadAsync(input.buffer);
	const xml = await zip.file('word/styles.xml')!.async('string');
	const exceptions = styles
		.map(([, name]) => `<w:lsdException w:name="${name}" w:semiHidden="0"/>`)
		.join('');
	zip.file(
		'word/styles.xml',
		xml.replace(
			'</w:docDefaults>',
			`</w:docDefaults><w:latentStyles w:defSemiHidden="1">${exceptions}</w:latentStyles>`,
		),
	);
	await openHome(page);
	await page
		.locator('#file-input')
		.setInputFiles({ ...input, buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
	const editor = page.locator('docx-editor');
	await editor.locator('.ProseMirror p', { hasText: 'Body paragraph alpha' }).click();
	await editor.getByRole('button', { name: 'Styles pane', exact: true }).click();
	const pane = editor.getByRole('complementary');
	for (const [, , label] of styles)
		await expect(pane.getByRole('button', { name: label, exact: true })).toBeVisible();
	await pane.getByRole('button', { name: 'Table of Figures', exact: true }).click();

	await page.locator('#actions-more').click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
	]);
	const saved = await JSZip.loadAsync(await readFile(await download.path()));
	const savedStyles = await saved.file('word/styles.xml')!.async('string');
	expect(savedStyles).toContain('w:styleId="TableofFigures"');
	expect(savedStyles).toContain('<w:name w:val="table of figures"/>');
	expect(await saved.file('word/document.xml')!.async('string')).toContain(
		'<w:pStyle w:val="TableofFigures"/>',
	);
});
