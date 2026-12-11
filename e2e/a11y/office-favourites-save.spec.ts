import { expect, openHome, test } from './support/suite';

test('a failed favourite change keeps the star unchanged and can be retried', async ({ page }) => {
	await page.addInitScript(() => {
		const { setItem } = Storage.prototype;
		Storage.prototype.setItem = function (key, value) {
			if (
				this === localStorage &&
				key.startsWith('suite-favourites-') &&
				sessionStorage.getItem('deny-favourite-save') === 'yes'
			)
				throw new DOMException('Internal test storage failure', 'QuotaExceededError');
			setItem.call(this, key, value);
		};
	});
	await openHome(page);
	await page.locator('[data-create="docx"]').click();
	await expect(page.locator('.document-host:not([hidden])')).toBeVisible({ timeout: 60_000 });
	await page.locator('#tabs [data-home]').click();
	const add = page.getByRole('button', { name: /^Add to favourites:/u });
	const remove = page.getByRole('button', { name: /^Remove from favourites:/u });
	const errors = page.getByRole('region', { name: 'Office errors' });
	const warning = 'Could not save the favourite change. Try selecting the star again.';
	await expect(add).toHaveAttribute('aria-pressed', 'false');

	await page.evaluate(() => sessionStorage.setItem('deny-favourite-save', 'yes'));
	await add.focus();
	await add.press('Enter');
	await expect(errors.getByRole('listitem')).toHaveText(warning);
	await expect(add).toBeFocused();
	await expect(add).toHaveAttribute('aria-pressed', 'false');
	await add.press('Enter');
	await expect(errors.getByRole('listitem')).toHaveCount(1);
	await expect(page.getByText('Internal test storage failure')).toHaveCount(0);

	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await page.evaluate(() => sessionStorage.removeItem('deny-favourite-save'));
	await add.press('Enter');
	await expect(remove).toHaveAttribute('aria-pressed', 'true');
	await page.reload();
	await expect(remove).toHaveAttribute('aria-pressed', 'true');

	await page.evaluate(() => sessionStorage.setItem('deny-favourite-save', 'yes'));
	await remove.press('Enter');
	await expect(errors.getByRole('listitem')).toHaveText(warning);
	await expect(remove).toHaveAttribute('aria-pressed', 'true');
	await page.evaluate(() => sessionStorage.removeItem('deny-favourite-save'));
	await remove.press('Enter');
	await expect(add).toHaveAttribute('aria-pressed', 'false');
	await page.reload();
	await expect(add).toHaveAttribute('aria-pressed', 'false');
	await expect(errors).toBeHidden();
});
