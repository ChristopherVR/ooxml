import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { wordDocument } from './support/fixtures';
import { expect, openHome, test } from './support/suite';

test('Word can apply latent List Number, undo, redo, and export the numbered document', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1800, height: 1000 });
	const file = await wordDocument();
	const zip = await JSZip.loadAsync(file.buffer);
	const styles = await zip.file('word/styles.xml')!.async('string');
	zip.file(
		'word/styles.xml',
		styles.replace(
			'</w:docDefaults>',
			'</w:docDefaults><w:latentStyles w:defSemiHidden="1"><w:lsdException w:name="List Number" w:semiHidden="0" w:unhideWhenUsed="1"/></w:latentStyles>',
		),
	);
	await openHome(page);
	await page
		.locator('#file-input')
		.setInputFiles({ ...file, buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
	const editor = page.locator('docx-editor');
	const paragraph = editor.locator('.ProseMirror p', { hasText: 'Body paragraph alpha' });
	await paragraph.click();
	await editor.getByRole('button', { name: 'Styles pane', exact: true }).click();
	await editor
		.getByRole('complementary')
		.getByRole('button', { name: 'List Number', exact: true })
		.click();
	await expect(paragraph).toHaveAttribute('data-list-label', '1.\t');
	await page.keyboard.press('Control+z');
	await expect(paragraph).not.toHaveAttribute('data-list-label', /1\./u);
	await page.keyboard.press('Control+y');
	await expect(paragraph).toHaveAttribute('data-list-label', '1.\t');
	await page.locator('#actions-more').click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
	]);
	const bytes = await readFile(await download.path());
	const exported = await JSZip.loadAsync(bytes);
	expect(await exported.file('word/styles.xml')!.async('string')).toContain(
		'w:styleId="ListNumber"',
	);
	expect(await exported.file('word/numbering.xml')!.async('string')).toContain(
		'w:pStyle w:val="ListNumber"',
	);
});
