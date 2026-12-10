import { expect, openHome, test } from './support/suite';

test('a failed local profile save keeps the edited fields and can retry', async ({ page }) => {
	await openHome(page);
	const account = page.locator('#profile-toggle');
	await expect(account).toHaveAccessibleName('Account manager for Your profile');
	await account.click();
	await page.getByRole('button', { name: 'View my profile', exact: true }).click();
	const dialog = page.getByRole('dialog', { name: 'My profile', exact: true });
	const name = dialog.getByRole('textbox', { name: 'Display name', exact: true });
	const workspace = dialog.getByRole('textbox', { name: 'Workspace name' });
	const save = dialog.getByRole('button', { name: 'Save profile', exact: true });
	const feedback = dialog.getByRole('alert');

	await name.fill('   ');
	await save.click();
	await expect(feedback).toHaveText('Enter a display name.');

	await name.fill('Synthetic reviewer');
	await workspace.fill('Synthetic workspace');
	await page.evaluate(() => {
		const setItem = Storage.prototype.setItem;
		Storage.prototype.setItem = function (key, value) {
			if (this === localStorage && key === 'ooxml-suite-profiles-v1') {
				Storage.prototype.setItem = setItem;
				throw new DOMException('Raw storage diagnostic must stay private', 'QuotaExceededError');
			}
			setItem.call(this, key, value);
		};
	});
	await save.click();
	await expect(feedback).toHaveText('Could not save your profile on this device. Try again.');
	await expect(dialog).toBeVisible();
	await expect(name).toHaveValue('Synthetic reviewer');
	await expect(workspace).toHaveValue('Synthetic workspace');
	await expect(account).toHaveAccessibleName('Account manager for Your profile');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
	await expect(save).toBeEnabled();

	await save.click();
	await expect(dialog).toBeHidden();
	await expect(account).toHaveAccessibleName('Account manager for Synthetic reviewer');
	await page.reload();
	await expect(account).toHaveAccessibleName('Account manager for Synthetic reviewer');
	await expect(page.locator('#workspace-name')).toHaveText('Synthetic workspace');
});
