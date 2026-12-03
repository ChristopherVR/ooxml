import { expect, test } from '@playwright/test';
import { editor, newWorkbook, pageErrors } from './helpers';

interface MergeEditor extends HTMLElement {
	workbook: { sheets: { merges: unknown[] }[] };
	select(ref: string): void;
}
const dialog = (page: import('@playwright/test').Page, name: string) =>
	editor(page).locator(`[data-dialog="${name}"]`);
const mergeCount = (page: import('@playwright/test').Page) =>
	editor(page).evaluate((node) => (node as MergeEditor).workbook.sheets[0]!.merges.length);

// Insert cells over a merged range the band cuts asks first, as Excel does (Cancel keeps the merge).
test('Insert cells asks before it unmerges a merged range', async ({ page }) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await editor(page).evaluate((node) => {
		const element = node as MergeEditor;
		const workbook = element.workbook;
		workbook.sheets[0]!.merges.push({ start: { row: 2, col: 0 }, end: { row: 2, col: 1 } });
		element.workbook = workbook;
		element.select('A1');
	});
	await page.keyboard.press('Control+Shift+=');
	const insert = dialog(page, 'insert-cells');
	await expect(insert).toBeVisible();
	await insert.getByLabel('Shift cells down').check();
	await insert.getByRole('button', { name: 'OK' }).click();
	const confirm = dialog(page, 'confirm');
	await expect(confirm).toContainText('some merged cells to unmerge');
	// Cancel leaves the merge and the dialog; Escape closes it.
	await confirm.getByRole('button', { name: 'Cancel' }).click();
	await expect(confirm).toBeHidden();
	expect(await mergeCount(page)).toBe(1);
	await insert.getByRole('button', { name: 'OK' }).click();
	await confirm.getByRole('button', { name: 'OK' }).click();
	await expect(insert).toBeHidden();
	expect(await mergeCount(page)).toBe(0);
	expect(errors).toEqual([]);
});
