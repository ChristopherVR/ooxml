import { expect, test } from '@playwright/test';

test('Add a tab Back restores the chosen app and reopening resets focus', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=add-tab-back-focus-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	const opener = page.getByRole('button', { name: 'Add tab', exact: true });
	const dialog = page.getByRole('dialog', { name: 'Add a tab', exact: true });
	const word = dialog.getByRole('button', { name: 'Choose Word', exact: true });
	const website = dialog.getByRole('button', { name: 'Choose Website', exact: true });
	const back = dialog.getByRole('button', { name: 'Back', exact: true });
	const name = dialog.getByRole('textbox', { name: 'Tab name', exact: true });
	await opener.press('Enter');
	await expect(word).toBeFocused();

	await word.press('Enter');
	await expect(name).toBeFocused();
	await back.press('Enter');
	await expect(word).toBeFocused();

	await website.press('Enter');
	await expect(name).toBeFocused();
	await back.press('Enter');
	await expect(website).toBeFocused();

	await page.keyboard.press('Escape');
	await expect(dialog).toBeHidden();
	await expect(opener).toBeFocused();
	await opener.press('Enter');
	await expect(word).toBeFocused();
});
