import { expect, test } from '@playwright/test';
import { editor, FRAMEWORKS, openSample, sheetTabs } from './helpers';

for (const framework of FRAMEWORKS) {
	test(`rejects an overlong sheet tab name without shortening it (${framework})`, async ({
		page,
	}) => {
		await openSample(page, framework);
		const tabs = sheetTabs(page);
		const sales = tabs.getByRole('tab', { name: 'Sales', exact: true });
		const field = tabs.getByRole('textbox', { name: 'Sheet name', exact: true });
		const valid = 'Quarterly household ledger 2026';
		const overlong = valid + ' revised';

		await sales.dblclick();
		await expect(field).toBeFocused();
		await page.keyboard.insertText(overlong);
		await page.keyboard.press('Enter');
		await expect(editor(page).locator('.xve-toast')).toContainText(
			'A sheet name can have at most 31 characters.',
		);
		await expect(field).toHaveValue(overlong);
		await expect(field).toBeFocused();
		await expect(tabs.getByRole('tab', { name: valid, exact: true })).toHaveCount(0);

		await page.keyboard.press('Escape');
		await expect(sales).toHaveAttribute('aria-selected', 'true');
		await sales.press('F2');
		await expect(field).toBeFocused();
		await page.keyboard.insertText(valid);
		await page.keyboard.press('Enter');
		await expect(field).toHaveCount(0);
		await expect(tabs.getByRole('tab', { name: valid, exact: true })).toBeFocused();
	});
}
