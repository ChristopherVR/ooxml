import { expect, test } from '@playwright/test';
import { editor, goToCell, grid, newWorkbook, ribbon, typeInActiveCell } from './helpers';
import { clickPivotAnalyzeCommand } from './pivot-commands';

test('Value Field Settings sets the number format of the report values, with undo', async ({
	page,
}) => {
	await newWorkbook(page);
	for (const [address, value] of [
		['A1', 'Category'],
		['B1', 'Amount'],
		['A2', 'Fruit'],
		['B2', '10'],
		['A3', 'Fruit'],
		['B3', '20'],
		['A4', 'Veg'],
		['B4', '5'],
	]) {
		await goToCell(page, address!);
		await typeInActiveCell(page, value!);
	}
	await goToCell(page, 'D1');
	await ribbon(page).getByRole('tab', { name: 'Insert', exact: true }).click();
	await ribbon(page).locator('[data-command="insert.pivot-table"]').click();
	const create = editor(page).locator('[data-dialog="create-pivot-table"]');
	await create.getByLabel('Source Range:', { exact: true }).fill('A1:B4');
	await create.getByLabel('Destination Cell:', { exact: true }).fill('D1');
	await create.getByLabel('Row Field:', { exact: true }).selectOption('Category');
	await create.getByLabel('Value Field:', { exact: true }).selectOption('Amount');
	await create.getByRole('button', { name: 'Number Format', exact: true }).click();
	const format = editor(page).locator('[data-dialog="format-cells"]');
	await expect(format.getByRole('tab')).toHaveCount(1);
	await format.getByRole('option', { name: 'Percentage' }).click();
	await format.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(format).toBeHidden();
	await create.getByRole('button', { name: 'OK', exact: true }).click();
	// Data rows and the grand total take the field's format; labels keep theirs.
	await expect(grid(page)).toContainText('3000.00%');
	await expect(grid(page)).toContainText('3500.00%');
	await expect(grid(page)).toContainText('Grand Total');

	await goToCell(page, 'D1');
	await clickPivotAnalyzeCommand(page, 'settings');
	const settings = editor(page).locator('[data-dialog="pivot-settings"]');
	await expect(settings.locator('[data-pivot-number-format]')).toHaveText('0.00%');
	await settings.getByRole('button', { name: 'Number Format', exact: true }).click();
	await format.getByRole('option', { name: 'General' }).click();
	await format.getByRole('button', { name: 'OK', exact: true }).click();
	await settings.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(grid(page)).not.toContainText('3500.00%');
	await page.keyboard.press('Control+Z');
	await expect(grid(page)).toContainText('3500.00%');
});
