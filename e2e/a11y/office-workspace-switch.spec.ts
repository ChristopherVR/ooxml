import { expect, openDocument, test } from './support/suite';

test('a failed local workspace switch keeps the open document and can be retried', async ({
	page,
}) => {
	await page.addInitScript(() => {
		const profiles = [
			{
				id: 'default',
				userId: 'first-user',
				name: 'First profile',
				organization: 'First workspace',
				email: '',
				title: '',
				photo: '',
			},
			{
				id: 'other',
				userId: 'other-user',
				name: 'Second profile',
				organization: 'Second workspace',
				email: '',
				title: '',
				photo: '',
			},
		];
		const key = 'ooxml-suite-profiles-v1';
		if (localStorage.getItem(key) === null)
			localStorage.setItem(key, JSON.stringify({ active: 'default', profiles }));
	});
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Keep this local edit.');

	await page.evaluate(() => {
		const write = Storage.prototype.setItem;
		Storage.prototype.setItem = function (key, value) {
			if (this === localStorage && key === 'ooxml-suite-profiles-v1') {
				Storage.prototype.setItem = write;
				throw new DOMException('Internal synthetic storage diagnostic.', 'QuotaExceededError');
			}
			write.call(this, key, value);
		};
	});

	const account = page.locator('#profile-toggle');
	const openSwitcher = async () => {
		await account.click();
		await page.getByRole('button', { name: 'Switch workspace', exact: true }).click();
	};
	await openSwitcher();
	const switcher = page.locator('#workspace-menu');
	const other = switcher.getByRole('button', { name: /Second workspace/u });
	await other.press('Enter');
	const alert = switcher.getByRole('alert');
	await expect(alert).toHaveText('Could not switch workspaces on this device. Try again.');
	await expect(other).toBeFocused();
	await expect(switcher.locator('[aria-current=true]')).toContainText('First workspace');
	await expect(editable).toContainText('Keep this local edit.');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
	await expect(page.locator('body')).not.toContainText('Internal synthetic storage diagnostic.');

	await Promise.all([page.waitForEvent('load'), other.press('Enter')]);
	await expect(account).toHaveAccessibleName('Account manager for Second profile');
	await expect(page.locator('docx-editor')).toHaveCount(0);

	await openSwitcher();
	const original = switcher.getByRole('button', { name: /First workspace/u });
	await Promise.all([page.waitForEvent('load'), original.press('Enter')]);
	await expect(account).toHaveAccessibleName('Account manager for First profile');
	await page.locator('#files button.file-name').first().click();
	await expect(editable).toContainText('Keep this local edit.');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
});
