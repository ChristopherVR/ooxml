import { readFile } from 'node:fs/promises';
import type { Locator, Page } from '@playwright/test';
import { expect, openDocument, test } from './support/suite';

async function createWordPdf(page: Page): Promise<Locator> {
	const editor = page.locator('docx-editor');
	await editor.locator('.dve-ribbon .file').click();
	await editor.locator('.dve-backstage .item', { hasText: 'Export' }).click();
	await editor
		.locator('[data-backstage-page="export"]')
		.getByRole('button', { name: 'Create PDF' })
		.click();
	return editor.locator('.dve-pdf-options-dialog');
}

test('Word File > Export opens PDF options and downloads a PDF from the Office suite', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const options = await createWordPdf(page);
	await expect(options).toBeVisible();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		options.getByRole('button', { name: 'Export', exact: true }).click(),
	]);
	expect(download.suggestedFilename()).toBe('Accessible report.pdf');
	const bytes = await readFile(await download.path());
	const pdf = bytes.toString('latin1');
	expect(pdf.startsWith('%PDF-')).toBe(true);
	expect(pdf).toContain('/Type /Page ');
	expect(pdf).toContain('/StructTreeRoot');
});

test('Word File > Export reports an unavailable PDF writer in the Office suite', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	await page.route('**/suite-assets/export-pdf-load-*.js', (route) => route.abort());
	const options = await createWordPdf(page);
	await expect(options).toBeVisible();
	await options.getByRole('button', { name: 'Export', exact: true }).click();
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors).toBeVisible();
	await expect(errors).toContainText('Could not load part of the app.');
});
