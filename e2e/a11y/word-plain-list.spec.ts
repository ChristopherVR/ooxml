import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { wordDocument } from './support/fixtures';
import { expect, openHome, test } from './support/suite';

for (const level of [1, 2, 3, 4, 5]) {
	const name = level === 1 ? 'List' : `List ${level}`;
	const id = level === 1 ? 'List' : `List${level}`;
	test(`Word applies and exports plain ${name} without adding a marker`, async ({
		page,
	}, testInfo) => {
		await page.setViewportSize({ width: 1800, height: 1000 });
		const input = await wordDocument();
		const zip = await JSZip.loadAsync(input.buffer);
		const styles = await zip.file('word/styles.xml')!.async('string');
		zip.file(
			'word/styles.xml',
			styles.replace(
				'</w:docDefaults>',
				`</w:docDefaults><w:latentStyles w:defSemiHidden="1"><w:lsdException w:name="${name}" w:semiHidden="0" w:unhideWhenUsed="1"/></w:latentStyles>`,
			),
		);
		await openHome(page);
		await page
			.locator('#file-input')
			.setInputFiles({ ...input, buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
		const editor = page.locator('docx-editor');
		const paragraph = editor.locator('.ProseMirror p', { hasText: 'Body paragraph alpha' });
		await paragraph.click();
		await editor.getByRole('button', { name: 'Styles pane', exact: true }).click();
		await editor.getByRole('complementary').getByRole('button', { name, exact: true }).click();
		await expect(paragraph).toHaveCSS('text-indent', '-24px');
		await expect(paragraph).not.toHaveAttribute('data-list-marker', /.+/u);
		await page.keyboard.press('Control+z');
		await expect(paragraph).not.toHaveCSS('text-indent', '-24px');
		await page.keyboard.press('Control+y');
		await expect(paragraph).toHaveCSS('text-indent', '-24px');
		await page.locator('#actions-more').click();
		const [download] = await Promise.all([
			page.waitForEvent('download'),
			page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
		]);
		const bytes = await readFile(await download.path());
		await download.saveAs(testInfo.outputPath(`word-plain-list-${level}.docx`));
		const exported = await JSZip.loadAsync(bytes);
		const xml = await exported.file('word/styles.xml')!.async('string');
		const entry = [...xml.matchAll(/<w:style\b[^>]*>[^]*?<\/w:style>/gu)].find(([style]) =>
			style.includes(`w:styleId="${id}"`),
		)?.[0];
		expect(entry).toContain(`<w:ind w:left="${level * 360}" w:hanging="360"/>`);
		expect(entry).not.toContain('<w:numPr');
		const body = await exported.file('word/document.xml')!.async('string');
		expect(body).toContain(`<w:pStyle w:val="${id}"/>`);
	});
}
