import { wordDocument } from './support/fixtures';
import { expect, openHome, test } from './support/suite';

test('an import save failure does not block the rest of the selection or a retry', async ({
	page,
}) => {
	await page.addInitScript(() => {
		const { transaction } = IDBDatabase.prototype;
		IDBDatabase.prototype.transaction = function (names, mode, options) {
			if (
				Array.isArray(names) &&
				names.includes('documents') &&
				mode === 'readwrite' &&
				sessionStorage.getItem('fail-next-import-write') === 'yes'
			) {
				sessionStorage.removeItem('fail-next-import-write');
				throw new DOMException('Private synthetic import failure', 'QuotaExceededError');
			}
			return transaction.call(this, names, mode, options);
		};
	});
	await openHome(page);
	const fixture = await wordDocument();
	const first = { ...fixture, name: 'First report.docx' };
	const second = { ...fixture, name: 'Second report.docx' };
	const input = page.locator('#file-input');
	const errors = page.getByRole('region', { name: 'Office errors' });
	await page.evaluate(() => sessionStorage.setItem('fail-next-import-write', 'yes'));
	await input.setInputFiles([first, second]);
	await expect(errors.getByRole('listitem')).toHaveText(
		'Could not save a selected file to this workspace. Open that file again to retry.',
	);
	await expect(page.getByText('Private synthetic import failure')).toHaveCount(0);
	await expect(page.getByRole('tab', { name: second.name })).toBeVisible({ timeout: 60_000 });
	await expect(page.getByRole('tab', { name: first.name })).toHaveCount(0);
	await errors.getByRole('button', { name: 'Dismiss errors' }).click();
	await input.setInputFiles(first);
	await expect(page.getByRole('tab', { name: first.name })).toBeVisible({ timeout: 60_000 });
	await page.locator('#tabs [data-home]').click();
	await page.reload();
	await expect(
		page.getByRole('button', { name: 'Add to favourites: First report.docx' }),
	).toHaveCount(1);
	await expect(
		page.getByRole('button', { name: 'Add to favourites: Second report.docx' }),
	).toHaveCount(1);
	await expect(errors).toBeHidden();
});
