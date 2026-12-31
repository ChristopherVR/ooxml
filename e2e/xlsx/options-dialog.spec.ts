import { expect, test, type Page } from '@playwright/test';
import { editor, goToCell, newWorkbook, pageErrors, ribbon } from './helpers';

const dialog = (page: Page) => editor(page).locator('office-ui-options-dialog');

async function openOptions(page: Page) {
	await ribbon(page).getByRole('button', { name: 'File', exact: true }).click();
	await editor(page).locator('[data-backstage-item="options"]').click();
	await expect(dialog(page).getByRole('tab').first()).toBeVisible();
}

test('every page of File > Options fits its window', async ({ page }) => {
	await newWorkbook(page);
	await openOptions(page);
	for (const tab of await dialog(page).getByRole('tab').all()) {
		await tab.click();
		const overflow = await dialog(page).evaluate((element) => {
			const pane = element.shadowRoot!.querySelector('#pane')!;
			return pane.scrollWidth - pane.clientWidth;
		});
		expect(overflow, (await tab.textContent()) ?? '').toBeLessThanOrEqual(0);
	}
});

test('File > Options > Accessibility works on the sheet and is kept', async ({ page }, info) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	const band = editor(page).locator('.xg-focus-band');
	const status = editor(page).getByRole('button', { name: /^Accessibility: / });
	await expect(status).toBeHidden();
	await openOptions(page);
	await dialog(page).getByRole('tab', { name: 'Accessibility' }).click();
	await dialog(page).getByLabel('Keep accessibility checker running while I work').check();
	await dialog(page).getByLabel('Highlight the row and column of the active cell').check();
	await dialog(page).getByRole('button', { name: 'OK' }).click();
	await goToCell(page, 'C4');
	await expect(band.first()).toBeVisible();
	await expect(status).toHaveText('Accessibility: Good to go');
	await page.keyboard.type('Total');
	await page.keyboard.press('Enter');
	await expect(status).toHaveText('Accessibility: Investigate');
	await status.click();
	await expect(editor(page).locator('.xve-a11y-pane')).toContainText('Default sheet name');
	await editor(page).locator('[data-id="pageLayout"]').click();
	await expect(editor(page).locator('.xpl-focus-band')).toHaveCount(2);
	await expect(editor(page).locator('.xpl-focus-band').first()).toBeVisible();
	await page.screenshot({ path: info.outputPath('page-layout-band.png') });
	await openOptions(page);
	await dialog(page).getByRole('tab', { name: 'Accessibility' }).click();
	await expect(
		dialog(page).getByLabel('Highlight the row and column of the active cell'),
	).toBeChecked();
	expect(errors).toEqual([]);
});
