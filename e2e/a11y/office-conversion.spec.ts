import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, openHome, test } from './support/suite';

test('Home asks separately for Word and PowerPoint copies and opens only native files', async ({
	page,
}) => {
	await openHome(page);
	const input = page.locator('#file-input');
	const accepted = (await input.getAttribute('accept'))?.split(',');
	for (const type of ['.doc', '.ppt', '.pdf', '.tsv']) expect(accepted).toContain(type);
	const doc = await readFile(
		new URL(
			'../../src/core/docx/load/__fixtures__/legacy-doc/structure-table-simple.doc',
			import.meta.url,
		),
	);
	const ppt = await readFile(new URL('../pptx/fixtures/sample-deck.ppt', import.meta.url));
	await input.setInputFiles([
		{ name: 'Report.doc', mimeType: 'application/msword', buffer: doc },
		{ name: 'Meeting.ppt', mimeType: 'application/vnd.ms-powerpoint', buffer: ppt },
	]);
	const word = page.getByRole('dialog', { name: 'Convert Word file' });
	await expect(word).toContainText('Report.docx');
	await expect(word.getByRole('button', { name: 'Cancel' })).toBeFocused();
	await page.keyboard.press('Tab');
	await expect(word.getByRole('button', { name: 'Import converted copy' })).toBeFocused();
	await page.keyboard.press('Enter');
	const slides = page.getByRole('dialog', { name: 'Convert PowerPoint file' });
	await expect(slides).toContainText('Meeting.pptx');
	await expect(slides).toContainText('Macros stay in the original');
	await expect(page.locator('.pptxv')).toHaveCount(0);
	await slides.getByRole('button', { name: 'Import converted copy' }).click();
	await expect(page.locator('.pptxv').first()).toBeVisible();
	await page.getByRole('tab', { name: 'Report.docx' }).click();
	await expect(page.locator('docx-editor .ProseMirror').first()).toContainText('Before table');
	await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
	await expect(page.locator('#files .file-name')).toHaveCount(2);
	for (const name of ['Report.docx', 'Meeting.pptx']) {
		await expect(page.locator('#files .file-name').filter({ hasText: name })).toBeVisible();
	}
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

test('Dropping a TSV keeps formulas as text through download', async ({ page }) => {
	await openHome(page);
	const files = await page.evaluateHandle(() => {
		const transfer = new DataTransfer();
		transfer.items.add(
			new File(['Code\tAmount\tEquation\n00123\t42\t=1+1'], 'Sales.TSV', {
				type: 'text/tab-separated-values',
			}),
		);
		return transfer;
	});
	await page.locator('body').dispatchEvent('drop', { dataTransfer: files });
	const excel = page.getByRole('dialog', { name: 'Convert Excel file' });
	await expect(excel).toContainText('Formulas stay as text');
	await excel.getByRole('button', { name: 'Import converted copy' }).click();
	await expect(page.locator('xlsx-editor')).toBeVisible();
	await page.locator('#tabs').getByRole('tab', { name: 'Home', exact: true }).click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('button', { name: 'Download Sales.xlsx' }).click(),
	]);
	expect(download.suggestedFilename()).toBe('Sales.xlsx');
	const workbook = await JSZip.loadAsync(await readFile(await download.path()));
	const sheet = await workbook.file('xl/worksheets/sheet1.xml')!.async('string');
	const strings = (await workbook.file('xl/sharedStrings.xml')?.async('string')) ?? '';
	expect(sheet).not.toMatch(/<f[\s>]/u);
	expect(sheet + strings).toContain('=1+1');
	expect(sheet + strings).toContain('00123');
});

test('A PDF opens as an editable Word copy after a conversion warning', async ({ page }) => {
	await openHome(page);
	const pdf = await readFile(
		new URL(
			'../../src/core/docx/pdf-import/__fixtures__/bold-line-in-paragraph.pdf',
			import.meta.url,
		),
	);
	await page
		.locator('#file-input')
		.setInputFiles({ name: 'Article.pdf', mimeType: 'application/pdf', buffer: pdf });
	const word = page.getByRole('dialog', { name: 'Convert Word file' });
	await expect(word).toContainText('Article.docx');
	await expect(word).toContainText('PDF itself is unchanged');
	await word.getByRole('button', { name: 'Import converted copy' }).click();
	await expect(page.getByRole('tab', { name: 'Article.docx' })).toBeVisible();
	const editor = page.locator('docx-editor .ProseMirror').first();
	await expect(editor).toContainText('Heading');
	await expect(editor).toBeEditable();
});
