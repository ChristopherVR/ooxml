import { expect, openHome, test } from './support/suite';

for (const [kind, filename] of [
	['docx', 'Document 1.docx'],
	['xlsx', 'Workbook 1.xlsx'],
] as const) {
	test(`dragging the ${kind.toUpperCase()} tab into Search inserts just its filename`, async ({
		page,
	}) => {
		await openHome(page);
		await page.locator(`#create-row [data-create="${kind}"]`).click();
		const tab = page.locator('#tabs .file-tab').filter({ hasText: filename });
		await expect(tab).toBeVisible();
		await page.locator('#tabs [data-home]').click();
		const target = page.getByRole('searchbox', { name: 'Search files' });
		await target.evaluate((input) => {
			input.addEventListener('drop', (e) => {
				input.dataset.droppedTab = (e as DragEvent).dataTransfer?.getData(
					'application/x-ooxml-tab',
				);
			});
		});
		await tab.locator('.tab-name').dragTo(target);
		await expect(target).toHaveValue(filename);
		await expect(target).toHaveAttribute('data-dropped-tab', (await tab.getAttribute('data-tab'))!);
	});
}
