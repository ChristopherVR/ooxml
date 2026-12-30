import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { buildPdf, stream } from '../../src/core/pdf/test-support/build';
import { expect, openHome, settle, test } from './support/suite';
import { axeViolations } from './support/axe';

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
	await excel.getByRole('button', { name: 'Preview converted text' }).click();
	await expect(excel.locator('#import-excerpt')).toContainText('00123 · 42 · =1+1');
	await expect(page.locator('xlsx-editor')).toHaveCount(0);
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
	await word.getByRole('button', { name: 'Preview converted text' }).press('Enter');
	await expect(word.locator('#import-excerpt')).toContainText('Heading');
	await word.getByRole('button', { name: 'Import converted copy' }).click();
	await expect(page.getByRole('tab', { name: 'Article.docx' })).toBeVisible();
	const editor = page.locator('docx-editor .ProseMirror').first();
	await expect(editor).toContainText('Heading');
	await expect(editor).toBeEditable();
});

test('a conversion preview is local, renders text literally and leaves no file when cancelled', async ({
	page,
	context,
}) => {
	await page.setViewportSize({ width: 320, height: 620 });
	await openHome(page);
	const origin = new URL(page.url()).origin;
	const unexpected: string[] = [];
	context.on('request', (request) => {
		const url = new URL(request.url());
		// The service worker may still be storing the app's own files, some with a build stamp.
		const query = url.search && !/^\?v=\w+$/u.test(url.search);
		if (url.origin !== origin || query || request.method() !== 'GET')
			unexpected.push(request.url());
	});
	await page.locator('#file-input').setInputFiles({
		name: 'Records & orders.csv',
		mimeType: 'text/csv',
		buffer: Buffer.from('Code,Note\n00031,<i>Workshop materials</i>'),
	});
	const dialog = page.getByRole('dialog', { name: 'Convert Excel file' });
	const preview = dialog.getByRole('button', { name: 'Preview converted text' });
	await preview.press('Enter');
	const excerpt = dialog.locator('#import-excerpt');
	await expect(excerpt).toContainText('00031 · <i>Workshop materials</i>');
	await expect(excerpt.locator('i')).toHaveCount(0);
	await expect(page.locator('#files tr')).toHaveCount(0);
	await expect(dialog.getByRole('button', { name: 'Cancel' })).toBeInViewport();
	await expect(dialog.getByRole('button', { name: 'Import converted copy' })).toBeInViewport();
	await settle(page);
	expect(await dialog.evaluate((node) => node.scrollWidth <= node.clientWidth)).toBe(true);
	expect(await axeViolations(page)).toEqual([]);
	await dialog.getByRole('button', { name: 'Hide converted text' }).click();
	await expect(excerpt).toBeHidden();
	await preview.click();
	await page.keyboard.press('Escape');
	await expect(dialog).toBeHidden();
	await expect(page.locator('#import-excerpt')).toHaveCount(0);
	expect(unexpected).toEqual([]);
	await page.reload();
	await expect(page.locator('#empty-title')).toBeVisible();
	await expect(page.locator('#files tr')).toHaveCount(0);
});

test('a PDF page change refreshes the scan notes, preview and saved Word document together', async ({
	page,
}) => {
	await page.setViewportSize({ width: 320, height: 640 });
	await openHome(page);
	const buffer = Buffer.from(
		buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 /MediaBox [0 0 612 792] >>',
			...[6, 7, 8].map(
				(id) =>
					`<< /Type /Page /Parent 2 0 R /Contents ${id} 0 R /Resources << /Font << /F1 9 0 R >> /XObject << /Im 10 0 R >> >> >>`,
			),
			stream('', 'BT /F1 18 Tf 72 520 Td (Opening remarks) Tj ET'),
			stream('', 'q 612 0 0 792 0 0 cm /Im Do Q'),
			stream('', 'BT /F1 18 Tf 72 520 Td (Workshop expenses) Tj ET'),
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceGray /BitsPerComponent 8',
				new Uint8Array([0, 255, 255, 0]),
			),
		]),
	);
	await page
		.locator('#file-input')
		.setInputFiles({ name: 'Minutes.pdf', mimeType: 'application/pdf', buffer });
	const dialog = page.getByRole('dialog', { name: 'Convert Word file' });
	const first = dialog.getByRole('spinbutton', { name: 'First page' });
	const last = dialog.getByRole('spinbutton', { name: 'Last page' });
	const preview = dialog.getByRole('button', { name: 'Preview converted text' });
	const apply = dialog.getByRole('button', { name: 'Update copy' });
	const accept = dialog.getByRole('button', { name: 'Import converted copy' });
	await dialog.locator('summary').press('Enter');
	await expect(dialog.locator('dt')).toHaveText('Page 2');
	await expect(dialog.locator('dd')).toContainText('kept as a picture');
	await settle(page);
	expect(await axeViolations(page)).toEqual([]);
	expect(await dialog.evaluate((node) => node.scrollWidth <= node.clientWidth)).toBe(true);
	await preview.click();
	const excerpt = dialog.locator('#import-excerpt');
	await expect(excerpt).toContainText('Opening remarks');
	await first.fill('3');
	await last.fill('2');
	await expect(excerpt).toBeHidden();
	await expect(accept).toBeDisabled();
	await expect(apply).toBeDisabled();
	await expect(preview).toBeDisabled();
	await last.fill('3');
	await apply.click();
	await expect(dialog).toContainText('Minutes (page 3).docx');
	await expect(dialog.locator('summary')).toBeHidden();
	await expect(dialog).not.toContainText('kept as a picture');
	await preview.click();
	await expect(excerpt).toContainText('Workshop expenses');
	await expect(excerpt).not.toContainText('Opening remarks');
	await expect(accept).toBeInViewport();
	await accept.click();
	const editor = page.locator('docx-editor .ProseMirror').first();
	await expect(editor).toContainText('Workshop expenses');
	await expect(editor).not.toContainText('Opening remarks');
	// At phone widths the document region keeps the full name even when its tab is hidden.
	const saved = page.getByRole('region', { name: 'Minutes (page 3).docx' });
	await expect(saved).toBeVisible();
	await page.reload();
	await expect(saved).toBeVisible();
	await expect(editor).toContainText('Workshop expenses');
	await expect(editor).not.toContainText('Opening remarks');
});
