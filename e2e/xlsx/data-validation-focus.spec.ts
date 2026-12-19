import { expect, test } from '@playwright/test';
import {
	clickRibbonControl,
	editor,
	FRAMEWORKS,
	goToCell,
	newWorkbook,
	openLanding,
	ribbon,
} from './helpers';

for (const framework of FRAMEWORKS) {
	test(`data validation opens the tab with the missing maximum (${framework})`, async ({
		page,
	}) => {
		await openLanding(page, framework);
		await newWorkbook(page);
		await goToCell(page, 'B2');
		const openRule = async () => {
			await ribbon(page).getByRole('tab', { name: 'Data', exact: true }).click();
			await clickRibbonControl(
				page,
				ribbon(page).locator('[data-command="data.validation"]').first(),
			);
		};
		await openRule();
		const dialog = editor(page).locator('[data-dialog="data-validation"]');
		await dialog.getByLabel('Allow:', { exact: true }).selectOption('whole');
		await dialog.getByLabel('Minimum:', { exact: true }).fill('0');
		await dialog.getByRole('tab', { name: 'Error Alert', exact: true }).click();
		const title = dialog.getByLabel('Title:', { exact: true }).filter({ visible: true });
		await title.fill('Out of range');

		const ok = dialog.getByRole('button', { name: 'OK', exact: true });
		await ok.click();
		await expect(dialog.getByRole('tab', { name: 'Settings', exact: true })).toHaveAttribute(
			'aria-selected',
			'true',
		);
		const maximum = dialog.getByLabel('Maximum:', { exact: true });
		await expect(maximum).toBeFocused();
		await expect(maximum).toHaveAttribute('aria-invalid', 'true');
		await maximum.fill('5');
		await expect(maximum).not.toHaveAttribute('aria-invalid', 'true');
		await ok.click();
		await expect(dialog).toBeHidden();

		await openRule();
		await expect(dialog.getByLabel('Minimum:', { exact: true })).toHaveValue('0');
		await expect(maximum).toHaveValue('5');
		await dialog.getByRole('tab', { name: 'Error Alert', exact: true }).click();
		await expect(title).toHaveValue('Out of range');
	});
}
