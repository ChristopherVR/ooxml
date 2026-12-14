import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, openHome, test } from './support/suite';

test('Word saves distinct column, page and line keyboard breaks in DOCX', async ({
	page,
}, testInfo) => {
	const source = new JSZip();
	source.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	source.file(
		'_rels/.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
	);
	source.file(
		'word/document.xml',
		'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>blue red</w:t></w:r></w:p><w:sectPr><w:cols w:num="2"/></w:sectPr></w:body></w:document>',
	);
	await openHome(page);
	await page.locator('#file-input').setInputFiles({
		name: 'breaks.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await source.generateAsync({ type: 'nodebuffer' }),
	});
	const paragraph = page.locator('docx-editor .ProseMirror p', { hasText: 'blue red' });
	await expect(paragraph).toHaveText('blue red');
	await paragraph.click();
	await page.keyboard.press('Home');
	for (let i = 0; i < 4; i++) await page.keyboard.press('ArrowRight');
	await page.keyboard.press('Control+Shift+Enter');
	await expect(page.locator('docx-editor [data-docx-break="column"]')).toHaveCount(1);
	await page.keyboard.press('Control+Enter');
	await expect(page.locator('docx-editor [data-docx-break="page"]')).toHaveCount(1);
	await page.keyboard.press('Shift+Enter');
	await page.keyboard.press('Control+s');
	await expect(page.locator('#status')).toHaveText('Saved to this device');

	await page.locator('#actions-more').click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
	]);
	await download.saveAs(testInfo.outputPath('keyboard-breaks.docx'));
	const exported = await JSZip.loadAsync(await readFile(await download.path()));
	const xml = await exported.file('word/document.xml')?.async('string');
	expect(xml).toBeDefined();
	expect(xml?.match(/<w:br w:type="column"\/>/gu)).toHaveLength(1);
	expect(xml?.match(/<w:br w:type="page"\/>/gu)).toHaveLength(1);
	expect(xml?.match(/<w:br(?: w:type="textWrapping")?\/>/gu)).toHaveLength(1);
	expect(xml).toContain('>blue</w:t>');
	expect(xml).toContain('> red</w:t>');
});
