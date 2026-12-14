import { expect, test } from '@playwright/test';

test('Settings search clears before Escape closes Settings', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=settings-clear-search-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	const opener = page.getByRole('button', { name: 'Settings and more', exact: true });
	await opener.press('Enter');
	await page.getByRole('menuitem', { name: 'Settings', exact: true }).press('Enter');
	const dialog = page.getByRole('dialog', { name: 'Settings', exact: true });
	const search = dialog.getByRole('searchbox', { name: 'Search settings', exact: true });
	await search.fill('theme');
	await expect(dialog.getByRole('button', { name: /^Theme Appearance/u })).toBeVisible();

	await search.dispatchEvent('keydown', {
		key: 'Escape',
		isComposing: true,
		bubbles: true,
		composed: true,
		cancelable: true,
	});
	await expect(search).toHaveValue('theme');
	await expect(search).toBeFocused();

	await search.press('Escape');
	await expect(dialog).toBeVisible();
	await expect(search).toHaveValue('');
	await expect(search).toBeFocused();
	await expect(dialog.getByRole('button', { name: /^Theme Appearance/u })).toHaveCount(0);

	await search.press('Escape');
	await expect(dialog).toBeHidden();
	await expect(opener).toBeFocused();
});
