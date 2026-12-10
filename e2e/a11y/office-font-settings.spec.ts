import type { Page } from '@playwright/test';
import { expect, openHome, test } from './support/suite';

async function openFonts(page: Page) {
	await page.getByRole('button', { name: 'Appearance', exact: true }).first().click();
	const settings = page.locator('#settings-dialog');
	await settings.getByRole('tab', { name: 'Fonts', exact: true }).click();
	return settings;
}

test('warns when Office cannot save a font choice and retries without resetting it', async ({
	page,
}) => {
	await page.addInitScript(() => {
		const { setItem } = Storage.prototype;
		Storage.prototype.setItem = function (key, value) {
			if (
				this === localStorage &&
				key === 'ooxml-suite-fonts' &&
				sessionStorage.getItem('deny-font-save') === 'yes'
			)
				throw new DOMException('Internal test storage failure', 'QuotaExceededError');
			setItem.call(this, key, value);
		};
	});
	await openHome(page);
	await page.evaluate(() => sessionStorage.setItem('deny-font-save', 'yes'));
	const settings = await openFonts(page);
	const off = settings.getByRole('radio', { name: /Do not download fonts/u });
	const warning = settings.getByText(/Could not save the font setting/u);
	const retry = settings.getByRole('button', { name: 'Retry saving font setting' });
	await off.check();
	await expect(off).toBeChecked();
	await expect(warning).toBeVisible();
	await expect(settings.getByText('Internal test storage failure')).toHaveCount(0);
	await expect(retry).toBeVisible();
	await retry.click();
	await expect(warning).toBeVisible();
	await expect(off).toBeChecked();
	expect(await page.evaluate(() => localStorage.getItem('ooxml-suite-fonts'))).toBeNull();

	await page.evaluate(() => sessionStorage.removeItem('deny-font-save'));
	await retry.click();
	await expect(warning).toHaveCount(0);
	await expect(retry).toBeHidden();
	await expect(off).toBeFocused();
	const saved = await page.evaluate(() => localStorage.getItem('ooxml-suite-fonts'));
	expect(saved && JSON.parse(saved)).toMatchObject({ mode: 'off' });

	await page.reload();
	const reopened = await openFonts(page);
	await expect(reopened.getByRole('radio', { name: /Do not download fonts/u })).toBeChecked();
	await expect(reopened.getByText(/Could not save the font setting/u)).toHaveCount(0);
});
