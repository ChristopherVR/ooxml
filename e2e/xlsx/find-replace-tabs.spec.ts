import { expect, test } from '@playwright/test';
import { editor, FRAMEWORKS, grid, newWorkbook, typeInActiveCell } from './helpers';

for (const framework of FRAMEWORKS) {
	test(`Find and Replace tab arrows activate the visible controls in ${framework}`, async ({
		page,
	}) => {
		await newWorkbook(page, framework);
		await typeInActiveCell(page, 'needle');
		await grid(page).focus();
		await page.keyboard.press('Control+f');
		const dialog = editor(page).locator('[data-dialog="find-replace"]');
		const find = dialog.getByRole('tab', { name: 'Find', exact: true });
		const replace = dialog.getByRole('tab', { name: 'Replace', exact: true });
		const replaceAll = dialog.getByRole('button', { name: 'Replace All' });
		await dialog.getByLabel('Find what:').fill('needle');
		await find.press('ArrowRight');
		await expect(replace).toBeFocused();
		await expect(replaceAll).toBeVisible();
		await dialog.getByLabel('Replace with:').fill('thread');
		await replaceAll.click();
		await replace.press('ArrowLeft');
		await expect(find).toBeFocused();
		await expect(replaceAll).toBeHidden();
		await dialog.getByLabel('Find what:').fill('thread');
		await dialog.getByRole('button', { name: 'Find All' }).click();
		await expect(dialog.locator('tbody tr')).toHaveText('Sheet1A1thread');
	});
}
