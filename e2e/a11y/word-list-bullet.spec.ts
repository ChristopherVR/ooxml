import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { wordDocument } from './support/fixtures';
import { expect, openHome, test } from './support/suite';

for (const level of [1, 2, 3, 4, 5]) {
	const name = level === 1 ? 'List Bullet' : `List Bullet ${level}`;
	const id = level === 1 ? 'ListBullet' : `ListBullet${level}`;
	test(`Word renders latent ${name} and preserves its native Symbol marker in DOCX`, async ({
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
		await expect(paragraph).toHaveAttribute('data-list-marker', '\u2022');
		const marker = await paragraph.evaluate((element) => {
			const style = getComputedStyle(element, '::before');
			return { content: style.content, position: style.position, left: style.left };
		});
		expect(marker).toEqual({ content: '"\u2022"', position: 'absolute', left: '-24px' });
		await page.keyboard.press('Control+z');
		await expect(paragraph).not.toHaveAttribute('data-list-marker', '\u2022');
		await page.keyboard.press('Control+y');
		await expect(paragraph).toHaveAttribute('data-list-marker', '\u2022');
		await page.locator('#actions-more').click();
		const [download] = await Promise.all([
			page.waitForEvent('download'),
			page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
		]);
		const bytes = await readFile(await download.path());
		await download.saveAs(testInfo.outputPath(`word-list-bullet-${level}-output.docx`));
		const exported = await JSZip.loadAsync(bytes);
		expect(await exported.file('word/styles.xml')!.async('string')).toContain(`w:styleId="${id}"`);
		const numbering = await exported.file('word/numbering.xml')!.async('string');
		expect(numbering).toContain('<w:numFmt w:val="bullet"/>');
		expect(numbering).toContain(`<w:pStyle w:val="${id}"/>`);
		expect(numbering).toContain('<w:lvlText w:val="\uf0b7"/>');
		expect(numbering).toContain('w:ascii="Symbol"');
		expect(numbering).toContain(`w:left="${level * 360}"`);
		expect(numbering).toContain('w:hanging="360"');
	});
}
