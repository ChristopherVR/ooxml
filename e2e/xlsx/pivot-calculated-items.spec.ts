import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, test, type Page } from '@playwright/test';
import { editor, formulaBarValue, goToCell, newWorkbook, ribbon } from './helpers';

// A workbook saved by Excel 16 (src/core/xlsx/__fixtures__/generate-excel-pivot-calculated.ps1):
// Category on rows, Region on columns with the calculated item Both = East + West.
async function loadFixture(page: Page, name: string) {
	const fixture = readFileSync(
		resolve(process.cwd(), `../../src/core/xlsx/__fixtures__/excel-pivot-${name}.xlsx`),
	);
	await editor(page).evaluate(
		async (node, bytes) =>
			(node as unknown as { load(data: Uint8Array, name: string): Promise<void> }).load(
				new Uint8Array(bytes),
				'pivot.xlsx',
			),
		[...fixture],
	);
}

async function openCalculatedItem(page: Page) {
	await goToCell(page, 'A5');
	await ribbon(page).getByRole('tab', { name: 'PivotTable Analyze' }).click();
	await ribbon(page).getByRole('button', { name: 'Fields, Items & Sets', exact: true }).click();
	await editor(page).getByRole('menuitem', { name: 'Calculated Item', exact: true }).click();
	return editor(page).locator('[data-dialog="pivot-calculated-item"]');
}

test.beforeEach(async ({ page }) => newWorkbook(page));

test('adds, edits and deletes a calculated item of an Excel report', async ({ page }) => {
	await loadFixture(page, 'calc-item');
	await goToCell(page, 'D8');
	await expect.poll(() => formulaBarValue(page)).toBe('87');

	let dialog = await openCalculatedItem(page);
	await expect(dialog.getByLabel('Field:', { exact: true })).toHaveValue('Region');
	await expect(dialog.getByLabel('Name:', { exact: true })).toHaveValue('Both');
	await expect(dialog.getByLabel('Formula:', { exact: true })).toHaveValue(
		'=Region[East]+Region[West]',
	);
	await dialog.getByLabel('Name:', { exact: true }).fill('Gap');
	const formula = dialog.getByLabel('Formula:', { exact: true });
	await formula.fill('=');
	await dialog.getByLabel('Items:', { exact: true }).selectOption('West');
	await dialog.getByRole('button', { name: 'Insert Item', exact: true }).click();
	await expect(formula).toHaveValue('=Region[West]');
	await formula.press('End');
	await formula.pressSequentially('-East');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(dialog).toBeHidden();
	// Gap per category: 3, 30 and 10; the grand total adds every item's column.
	await goToCell(page, 'E8');
	await expect.poll(() => formulaBarValue(page)).toBe('43');
	await goToCell(page, 'F8');
	await expect.poll(() => formulaBarValue(page)).toBe('217');

	dialog = await openCalculatedItem(page);
	await dialog.getByLabel('Name:', { exact: true }).fill('Gap');
	await dialog.getByLabel('Formula:', { exact: true }).fill('');
	await expect(dialog.getByLabel('Formula:', { exact: true })).toHaveValue('');
	await expect(dialog.getByLabel('Name:', { exact: true })).toHaveValue('Gap');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(dialog).toBeHidden();
	await goToCell(page, 'E8');
	await expect.poll(() => formulaBarValue(page)).toBe('174');
});

test('refuses a calculated item that refers to itself', async ({ page }) => {
	await loadFixture(page, 'calc-item');
	const dialog = await openCalculatedItem(page);
	await dialog.getByLabel('Name:', { exact: true }).fill('Loop');
	await dialog.getByLabel('Formula:', { exact: true }).fill('=Loop+East');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(editor(page).locator('.xve-toast')).toContainText(
		'A calculated item cannot refer to itself.',
	);
	await expect(dialog).toBeVisible();
});
