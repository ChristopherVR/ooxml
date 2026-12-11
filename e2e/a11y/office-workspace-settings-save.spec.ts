import { expect, openHome, test } from './support/suite';

test('reports when a live workspace preference could not save and retries it', async ({ page }) => {
	await page.addInitScript(() => {
		const { setItem } = Storage.prototype;
		Storage.prototype.setItem = function (key, value) {
			if (
				this === localStorage &&
				key === 'ooxml-suite-settings' &&
				sessionStorage.getItem('deny-workspace-save') === 'yes'
			)
				throw new DOMException('Internal test workspace failure', 'QuotaExceededError');
			setItem.call(this, key, value);
		};
	});
	await openHome(page);
	await page.getByRole('button', { name: 'Appearance', exact: true }).first().click();
	const dialog = page.locator('#settings-dialog');
	const warning = dialog.getByText(/Could not save workspace settings/u);
	const retry = dialog.getByRole('button', { name: 'Retry saving workspace settings' });
	const motion = dialog.locator('[data-key=reduceMotion] input');
	await page.evaluate(() => sessionStorage.setItem('deny-workspace-save', 'yes'));
	await motion.check();
	await expect(page.locator('html')).toHaveClass(/reduce-motion/u);
	await expect(warning).toBeVisible();
	await expect(page.getByText('Internal test workspace failure')).toHaveCount(0);
	await dialog.getByRole('tab', { name: 'View', exact: true }).click();
	await expect(warning).toBeVisible();
	await retry.click();
	await expect(warning).toBeVisible();
	await page.evaluate(() => sessionStorage.removeItem('deny-workspace-save'));
	await retry.click();
	await expect(warning).toHaveCount(0);
	await expect(dialog.getByRole('tab', { name: 'View', exact: true })).toBeFocused();
	await page.reload();
	await expect(page.locator('html')).toHaveClass(/reduce-motion/u);
});
