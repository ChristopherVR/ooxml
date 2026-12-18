import { expect, test, type Page } from '@playwright/test';
import type { Workbook } from 'ooxml-core/xlsx';
import {
	editor,
	FRAMEWORKS,
	formulaBar,
	goToCell,
	grid,
	nameBox,
	newWorkbook,
	typeInActiveCell,
} from './helpers';

interface WorkbookEditor extends HTMLElement {
	workbook: Workbook;
	saveBytes(): Promise<Uint8Array>;
	load(bytes: Uint8Array, name: string): Promise<void>;
}

async function setR1C1(page: Page, enabled: boolean) {
	const host = editor(page);
	await host.getByRole('button', { name: 'File', exact: true }).click();
	await host.getByRole('button', { name: 'Options', exact: true }).click();
	const options = host.locator('office-ui-options-dialog');
	await options.getByRole('tab', { name: 'Formulas', exact: true }).click();
	await options.getByRole('checkbox', { name: 'R1C1 reference style' }).setChecked(enabled);
	await options.getByRole('button', { name: 'OK', exact: true }).click();
}

test('switches and saves R1C1 reference style while editing real worksheet formulas', async ({
	page,
}) => {
	await newWorkbook(page);
	await typeInActiveCell(page, '7');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=A1*2');
	await goToCell(page, 'B1');

	const column = grid(page).locator('.xg-hdr-col .xg-hd[data-index="1"]:visible');
	const bar = formulaBar(page).locator('textarea');
	await expect(column).toHaveText('B');
	await expect(bar).toHaveValue('=A1*2');
	await setR1C1(page, true);
	await expect(column).toHaveText('2');
	await expect(nameBox(page)).toHaveValue('R1C2');
	await expect(bar).toHaveValue('=RC[-1]*2');

	await nameBox(page).click();
	await nameBox(page).press('Control+a');
	await page.keyboard.type('RC[-1]');
	await nameBox(page).press('Enter');
	await expect(nameBox(page)).toHaveValue('R1C1');
	await page.keyboard.press('Control+g');
	const goTo = editor(page).locator('[data-dialog="go-to"]');
	await goTo.locator('input').fill('R1C2');
	await goTo.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(nameBox(page)).toHaveValue('R1C2');

	await goToCell(page, 'R1C2');
	await page.keyboard.type('=SUM(');
	await page.keyboard.press('ArrowLeft');
	await expect(bar).toHaveValue('=SUM(RC[-1]');
	await page.keyboard.press('F4');
	await expect(bar).toHaveValue('=SUM(R1C1');
	await page.keyboard.press('Enter');

	await goToCell(page, 'R1C2');
	await bar.click();
	await bar.press('Control+a');
	await page.keyboard.type('=R1C1+RC[-1]');
	await bar.press('Enter');
	await goToCell(page, 'R1C2');
	await expect(bar).toHaveValue('=R1C1+RC[-1]');
	await expect
		.poll(() =>
			editor(page).evaluate((node) => {
				const cell = (node as WorkbookEditor).workbook.sheets[0]?.rows.get(0)?.get(1);
				return [cell?.formula, cell?.value];
			}),
		)
		.toEqual(['$A$1+A1', 14]);

	await editor(page).evaluate(async (node) => {
		const host = node as WorkbookEditor;
		await host.load(await host.saveBytes(), 'r1c1.xlsx');
	});
	await goToCell(page, 'R1C2');
	await expect(column).toHaveText('2');
	await expect(bar).toHaveValue('=R1C1+RC[-1]');
	await setR1C1(page, false);
	await expect(nameBox(page)).toHaveValue('B1');
	await expect(column).toHaveText('B');
	await expect(bar).toHaveValue('=$A$1+A1');
});

for (const framework of FRAMEWORKS) {
	test(`Find All follows the workbook reference style in ${framework}`, async ({ page }) => {
		await newWorkbook(page, framework);
		await goToCell(page, 'C4');
		await typeInActiveCell(page, '=SUM(B3,$A$1)');
		for (const [enabled, address, formula] of [
			[true, 'R4C3', '=SUM(R[-1]C[-1],R1C1)'],
			[false, 'C4', '=SUM(B3,$A$1)'],
		] as const) {
			await setR1C1(page, enabled);
			await grid(page).focus();
			await page.keyboard.press('Control+f');
			const dialog = editor(page).locator('[data-dialog="find-replace"]');
			await dialog.getByLabel('Find what:').fill('SUM');
			await dialog.getByRole('button', { name: 'Find All' }).click();
			const row = dialog.locator('tbody tr');
			await expect(row.locator('td')).toHaveText(['Sheet1', address, formula]);
			await row.press('Enter');
			await expect(nameBox(page)).toHaveValue(address);
			await expect(formulaBar(page).locator('textarea')).toHaveValue(formula);
			await dialog.getByRole('button', { name: 'Close', exact: true }).last().click();
		}
	});
}
