import JSZip from 'jszip';
import { expect, openHome, test } from './support/suite';

test('Word opens and focuses an anchored comment draft with Ctrl+Alt+M', async ({ page }) => {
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
		'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>blue red</w:t></w:r></w:p></w:body></w:document>',
	);
	await openHome(page);
	await page.locator('#file-input').setInputFiles({
		name: 'review.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await source.generateAsync({ type: 'nodebuffer' }),
	});
	const word = page.locator('docx-editor');
	const paragraph = word.locator('.ProseMirror p', { hasText: 'blue red' });
	await paragraph.click();
	await page.keyboard.press('Home');
	for (let i = 0; i < 4; i++) await page.keyboard.press('Shift+ArrowRight');
	await page.keyboard.press('Control+Alt+m');

	const draft = word.getByRole('textbox', { name: 'New comment', exact: true });
	await expect(draft).toBeFocused();
	await draft.fill('Review the first word.');
	await page.keyboard.press('Control+Alt+m');
	await expect(draft).toHaveValue('Review the first word.');
	await expect(draft).toBeFocused();
	const pane = word.locator('office-ui-comments-pane');
	await pane.getByRole('button', { name: 'Add comment', exact: true }).click();
	await expect(pane.getByText('Review the first word.', { exact: true })).toBeVisible();
	await expect(paragraph.locator('[data-comment-ids]')).toHaveText('blue');
	await expect(paragraph).toHaveText('blue red');
});
