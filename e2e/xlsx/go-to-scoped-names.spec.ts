import { expect, test } from '@playwright/test';
import { createEditSession, createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import { editor, FRAMEWORKS, formulaBar, grid, openLanding } from './helpers';

for (const framework of FRAMEWORKS) {
	test(`Go To distinguishes worksheet-scoped names in ${framework}`, async ({ page }) => {
		const book = createWorkbook({ sheets: ['North', "O'Brien West"] });
		const session = createEditSession(book);
		session.setCellInput(0, 1, 0, 'north target');
		session.setCellInput(1, 2, 1, 'west target');
		session.setDefinedName({ name: 'TeamArea', localSheet: 0, formula: 'North!$A$2' });
		session.setDefinedName({ name: 'TeamArea', localSheet: 1, formula: "'O''Brien West'!$B$3" });
		await openLanding(page, framework);
		await page.locator('#landing-file').setInputFiles({
			name: 'team-ranges.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			buffer: Buffer.from(await saveXlsx(book)),
		});
		await expect(grid(page)).toBeVisible();
		await grid(page).focus();
		await page.keyboard.press('Control+g');
		const dialog = editor(page).locator('[data-dialog="go-to"]');
		await expect(dialog.getByRole('option')).toHaveText([
			'North!TeamArea',
			"'O''Brien West'!TeamArea",
		]);
		await dialog.getByRole('option', { name: "'O''Brien West'!TeamArea", exact: true }).click();
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();
		await expect(formulaBar(page).locator('textarea')).toHaveValue('west target');
		await grid(page).focus();
		await page.keyboard.press('Control+g');
		await dialog.locator('input').fill('north!teamarea');
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();
		await expect(formulaBar(page).locator('textarea')).toHaveValue('north target');
	});
}
