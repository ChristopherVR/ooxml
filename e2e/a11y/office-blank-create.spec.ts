import { expect, openHome, test } from './support/suite';

test('blank document creation reports a safe error and can be retried', async ({ page }) => {
	await page.addInitScript(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (names, mode, options) {
			const failure = sessionStorage.getItem('deny-document-create');
			if (Array.isArray(names) && names.includes('documents') && mode === 'readwrite' && failure) {
				sessionStorage.setItem('document-create-failed', failure);
				throw new DOMException('Private test document storage failure', failure);
			}
			return transaction.call(this, names, mode, options);
		};
	});
	await openHome(page);
	const create = page.locator('[data-create="docx"]');
	const editor = page.locator('.document-host:not([hidden])');
	const errors = page.getByRole('region', { name: 'Office errors' });

	await page.evaluate(() => sessionStorage.setItem('deny-document-create', 'AbortError'));
	await create.click();
	await expect
		.poll(() => page.evaluate(() => sessionStorage.getItem('document-create-failed')))
		.toBe('AbortError');
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not create the new file. Try creating it again.',
	);
	await expect(create).toBeFocused();
	await expect(editor).toBeHidden();
	await expect(page.getByText('Private test document storage failure')).toHaveCount(0);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();

	await page.evaluate(() => sessionStorage.setItem('deny-document-create', 'QuotaExceededError'));
	await create.press('Enter');
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not create the new file. Try creating it again.',
	);
	await expect(editor).toBeHidden();
	await expect(create).toBeFocused();
	await expect(page.getByText('Private test document storage failure')).toHaveCount(0);

	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await page.evaluate(() => sessionStorage.removeItem('deny-document-create'));
	await create.press('Enter');
	await expect(editor).toBeVisible({ timeout: 60_000 });
	await page.locator('#tabs [data-home]').click();
	await page.reload();
	await expect(
		page.getByRole('button', { name: /^Add to favourites: Document 1\.docx$/u }),
	).toHaveCount(1);
	await expect(errors).toBeHidden();
});
