import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { wordDocument } from './support/fixtures';
import { expect, openHome, test } from './support/suite';

for (const [name, id, color, rgb, fill, fillRgb, underline] of [
	['Hashtag', 'Hashtag', '2B579A', 'rgb(43, 87, 154)', 'E1DFDD', 'rgb(225, 223, 221)', false],
	['Mention', 'Mention', '2B579A', 'rgb(43, 87, 154)', 'E1DFDD', 'rgb(225, 223, 221)', false],
	[
		'Unresolved Mention',
		'UnresolvedMention',
		'605E5C',
		'rgb(96, 94, 92)',
		'E1DFDD',
		'rgb(225, 223, 221)',
		false,
	],
	['Smart Link', 'SmartLink', '0000FF', 'rgb(0, 0, 255)', 'F3F2F1', 'rgb(243, 242, 241)', true],
] as const) {
	test(`Word applies ${name} as plain character formatting and exports it`, async ({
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
		const para = editor.locator('.ProseMirror p', { hasText: 'Body paragraph alpha' });
		await para.click();
		await page.keyboard.press('Home');
		await page.keyboard.press('Shift+End');
		await editor.getByRole('button', { name: 'Styles pane', exact: true }).click();
		await editor.getByRole('complementary').getByRole('button', { name, exact: true }).click();
		const run = para.locator(`[data-docx-style="${id}"]`);
		await expect(run).toHaveText('Body paragraph alpha with a sentence for reading.');
		const paint = run.locator('span[style*="color:"]');
		await expect(paint).toHaveCSS('color', rgb);
		await expect(paint).toHaveCSS('background-color', fillRgb);
		if (underline) await expect(paint).toHaveCSS('text-decoration-line', 'underline');
		await expect(para.locator('a')).toHaveCount(0);
		await page.locator('#actions-more').click();
		const [download] = await Promise.all([
			page.waitForEvent('download'),
			page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
		]);
		const bytes = await readFile(await download.path());
		await download.saveAs(testInfo.outputPath(`native-inline-${id}.docx`));
		const exported = await JSZip.loadAsync(bytes);
		const styleXml = await exported.file('word/styles.xml')!.async('string');
		const entry = [...styleXml.matchAll(/<w:style\b[^>]*>[^]*?<\/w:style>/gu)].find(([style]) =>
			style.includes(`w:styleId="${id}"`),
		)?.[0];
		expect(entry).toContain(`<w:color w:val="${color}"/>`);
		expect(entry).toContain(`w:fill="${fill}"`);
		if (underline) expect(entry).toContain('<w:u w:val="single"/>');
		expect(await exported.file('word/document.xml')!.async('string')).toContain(
			`<w:rStyle w:val="${id}"/>`,
		);
	});
}
