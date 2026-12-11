import { expect, openHome, test } from './support/suite';

test('warns when Office cannot save appearance and retries without resetting the theme', async ({
	page,
}) => {
	await page.addInitScript(() => {
		const { setItem } = Storage.prototype;
		Storage.prototype.setItem = function (key, value) {
			if (
				this === localStorage &&
				key === 'ooxml-suite-theme' &&
				sessionStorage.getItem('deny-theme-save') === 'yes'
			)
				throw new DOMException('Internal test appearance failure', 'QuotaExceededError');
			setItem.call(this, key, value);
		};
	});
	await openHome(page);
	const original = await page.evaluate(() => localStorage.getItem('ooxml-suite-theme'));
	await page.evaluate(() => sessionStorage.setItem('deny-theme-save', 'yes'));
	await page.getByRole('button', { name: 'Appearance', exact: true }).first().click();
	const settings = page.locator('#settings-dialog');
	const mode = settings.getByRole('radio', { name: 'Dark', exact: true });
	const warning = settings.getByText(/Could not save the appearance setting/u);
	const retry = settings.getByRole('button', { name: 'Retry saving appearance' });
	await mode.check();
	await expect(mode).toBeChecked();
	await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
	await expect(warning).toBeVisible();
	await expect(page.getByText('Internal test appearance failure')).toHaveCount(0);
	await retry.click();
	await expect(warning).toBeVisible();
	expect(await page.evaluate(() => localStorage.getItem('ooxml-suite-theme'))).toBe(original);

	await page.evaluate(() => sessionStorage.removeItem('deny-theme-save'));
	await retry.click();
	await expect(warning).toHaveCount(0);
	await expect(retry).toBeHidden();
	await expect(mode).toBeFocused();
	const saved = await page.evaluate(() => localStorage.getItem('ooxml-suite-theme'));
	expect(saved && JSON.parse(saved)).toMatchObject({ mode: 'dark' });
});
