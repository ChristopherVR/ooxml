import { readFile } from 'node:fs/promises';
import { expect, openDocument, test } from './support/suite';

test('Excel export failures stay visible after a successful save, until dismissed', async ({
	page,
}) => {
	await openDocument(page, 'xlsx');
	await page.evaluate(() => {
		const click = HTMLAnchorElement.prototype.click;
		HTMLAnchorElement.prototype.click = function () {
			if (this.download.endsWith('.csv')) {
				HTMLAnchorElement.prototype.click = click;
				throw new Error('The spreadsheet download could not start.');
			}
			click.call(this);
		};
	});
	const editor = page.locator('xlsx-editor');
	await editor.getByRole('button', { name: 'File', exact: true }).click();
	await editor
		.locator('.item')
		.filter({ hasText: /^Export$/u })
		.click();
	await editor.getByRole('button', { name: 'Export as CSV' }).click();

	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'The spreadsheet download could not start.',
	);
	await page.keyboard.press('Control+s');
	await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');
	await expect(errors.getByRole('listitem')).toHaveCount(1);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await expect(errors).toBeHidden();
});

test('a failure to load the Office workspace is visible instead of leaving a blank shell', async ({
	page,
}) => {
	await page.route('**/suite-assets/main-*.js', (route) => route.abort());
	await page.goto('/?suite#/');
	await expect(page.getByRole('region', { name: 'Office errors' })).toContainText(
		'Could not load part of the app.',
	);
});

test('canceling Word PDF options does not report an error', async ({ page }) => {
	await openDocument(page, 'docx');
	const editor = page.locator('docx-editor');
	await editor.locator('.dve-ribbon .file').click();
	await editor.locator('.dve-backstage .item', { hasText: 'Export' }).click();
	await editor.getByRole('button', { name: 'Create PDF' }).click();
	const options = editor.locator('.dve-pdf-options-dialog');
	await options.getByRole('button', { name: 'Cancel' }).click();
	await expect(options).toBeHidden();
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});

test('Visio File > Export reports a PDF writer failure in the workspace without losing the drawing', async ({
	page,
}) => {
	await openDocument(page, 'vsdx');
	let missingWriter = false;
	await page.route('**/suite-assets/viewer-pdf-*.js', (route) => {
		missingWriter = true;
		return route.abort();
	});
	const viewer = page.locator('visio-viewer');
	await viewer.locator('office-ui-ribbon .file').click();
	await viewer.locator('[data-backstage-item="export"]').click();
	const exportButton = viewer.locator('[data-backstage-action="export-pdf"]').first();
	await exportButton.click();
	await expect.poll(() => missingWriter).toBe(true);
	const errors = page.getByRole('region', { name: 'Office errors' });
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not load part of the app. Check your connection, then reload the app.',
	);
	await expect(exportButton).toBeEnabled();
	const drawingStatus = viewer.locator('[data-status]');
	await expect(drawingStatus).toHaveCount(1);
	await expect(drawingStatus).not.toContainText(/Preparing the PDF|dynamically imported module/u);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await expect(errors).toBeHidden();
	await viewer.locator('.backstage').press('Escape');
	await expect(viewer.locator('svg.paper').first()).toBeVisible();
});

test('Visio File > Export still downloads the drawing when the PDF writer is available', async ({
	page,
}) => {
	await openDocument(page, 'vsdx');
	const viewer = page.locator('visio-viewer');
	await viewer.locator('office-ui-ribbon .file').click();
	await viewer.locator('[data-backstage-item="export"]').click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		viewer.locator('[data-backstage-action="export-pdf"]').first().click(),
	]);
	expect(download.suggestedFilename()).toBe('Process.pdf');
	const pdf = (await readFile(await download.path())).toString('latin1');
	expect(pdf.startsWith('%PDF-')).toBe(true);
	expect(pdf).toContain('/Type /Page');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});
