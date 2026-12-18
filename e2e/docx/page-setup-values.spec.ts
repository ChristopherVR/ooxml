import { expect, test } from '@playwright/test';
import { openSample } from './helpers';

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`Page Setup distinguishes a blank margin from zero (${framework})`, async ({ page }) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await openSample(page, framework);
		const word = page.locator('docx-editor');
		await word.locator('[role="tab"][data-tab="layout"]').click();
		const open = word.getByRole('button', { name: 'Page setup settings', exact: true });
		const dialog = word.locator('.dve-page-setup-dialog');
		await open.click();
		const left = dialog.getByRole('spinbutton', { name: 'Left', exact: true });
		const width = dialog.getByRole('spinbutton', { name: 'Width', exact: true });
		const ok = dialog.getByRole('button', { name: 'OK', exact: true });
		const warning = dialog.getByRole('alert');
		const originalWidth = await width.inputValue();

		await left.fill('');
		await left.press('Enter');
		await expect(dialog).toBeVisible();
		await expect(left).toBeFocused();
		await expect(ok).toBeDisabled();
		await expect(warning).toContainText('Enter measurements');

		await left.fill('0');
		await expect(ok).toBeEnabled();
		await width.fill('');
		await expect(ok).toBeDisabled();
		await expect(warning).toContainText('Enter measurements');
		await width.fill('-1');
		await expect(ok).toBeDisabled();
		await expect(warning).toContainText('Enter measurements');
		await width.fill(originalWidth);
		await expect(warning).toBeEmpty();
		await ok.click();
		await expect(dialog).toBeHidden();

		await open.click();
		await expect(left).toHaveValue('0');
		await expect(width).toHaveValue(originalWidth);
		expect(errors).toEqual([]);
	});
}
