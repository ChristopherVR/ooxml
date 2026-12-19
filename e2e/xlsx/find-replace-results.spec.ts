import { expect, test } from '@playwright/test';
import { editor, FRAMEWORKS, grid, newWorkbook, typeInActiveCell } from './helpers';

for (const framework of FRAMEWORKS) {
	test(`Find All stays current after Replace and Replace All in ${framework}`, async ({ page }) => {
		await newWorkbook(page, framework);
		await typeInActiveCell(page, 'apple');
		await typeInActiveCell(page, 'apple pie');
		await grid(page).focus();
		await page.keyboard.press('Control+h');
		const dialog = editor(page).locator('[data-dialog="find-replace"]');
		await dialog.getByLabel('Find what:').fill('apple');
		await dialog.getByLabel('Replace with:').fill('pear');
		await dialog.getByRole('button', { name: 'Find All', exact: true }).click();
		const rows = dialog.locator('tbody tr');
		await expect(rows).toHaveText(['Sheet1A1apple', 'Sheet1A2apple pie']);
		await rows.first().click();
		await dialog.getByRole('button', { name: 'Replace', exact: true }).click();
		await expect(rows).toHaveText(['Sheet1A2apple pie']);
		await expect(dialog.getByText('1 cell(s) found', { exact: true })).toBeVisible();
		await dialog.getByRole('button', { name: 'Replace All', exact: true }).click();
		await expect(rows).toHaveCount(0);
		await expect(dialog.getByText('0 cell(s) found', { exact: true })).toBeVisible();
	});
}
