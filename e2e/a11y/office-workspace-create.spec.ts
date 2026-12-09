import { expect, openDocument, test } from './support/suite';

test('failed creation leaves no duplicate workspace and the same form can retry', async ({
	page,
}) => {
	await openDocument(page, 'docx');
	const editable = page.locator('docx-editor .ProseMirror').first();
	await editable.focus();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Workshop draft remains.');
	const account = page.locator('#profile-toggle');
	await expect(account).toHaveAccessibleName('Account manager for Your profile');
	await page.evaluate(() => {
		const write = Storage.prototype.setItem;
		Storage.prototype.setItem = function (key, value) {
			if (
				this === localStorage &&
				key === 'ooxml-suite-profiles-v1' &&
				JSON.parse(value).active !== 'default'
			) {
				Storage.prototype.setItem = write;
				throw new DOMException('Internal synthetic storage diagnostic.', 'QuotaExceededError');
			}
			write.call(this, key, value);
		};
	});

	const openSwitcher = async () => {
		await account.click();
		await page.getByRole('button', { name: 'Switch workspace', exact: true }).click();
	};
	await openSwitcher();
	await page.getByRole('button', { name: 'Add a local workspace' }).click();

	const dialog = page.getByRole('dialog', { name: 'Add a local profile' });
	const field = dialog.getByRole('textbox', { name: 'Profile name' });
	const create = dialog.getByRole('button', { name: 'Create profile' });
	const alert = dialog.getByRole('alert');
	await field.fill('Workshop');
	await create.press('Enter');

	await expect(create).toBeEnabled();
	expect(
		await page.evaluate(() => {
			const state = JSON.parse(localStorage.getItem('ooxml-suite-profiles-v1') ?? '{}');
			return { active: state.active, names: state.profiles.map((p: { name: string }) => p.name) };
		}),
	).toEqual({ active: 'default', names: ['Your profile'] });
	await expect(alert).toHaveText('Could not create a workspace on this device. Try again.');
	await expect(field).toHaveValue('Workshop');
	await expect(create).toBeFocused();
	await expect(editable).toContainText('Workshop draft remains.');
	await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();
	await expect(page.locator('body')).not.toContainText('Internal synthetic storage diagnostic.');

	await Promise.all([page.waitForEvent('load'), create.press('Enter')]);
	await expect(account).toHaveAccessibleName('Account manager for Workshop');
	await openSwitcher();
	const switcher = page.locator('#workspace-menu');
	await expect(switcher.getByRole('button', { name: /Workshop/u })).toHaveCount(1);
	await expect(switcher.locator('[aria-current=true]')).toContainText('Workshop');
	const original = switcher.getByRole('button', { name: /Your profile/u });
	await expect(original).toHaveCount(1);
	await Promise.all([page.waitForEvent('load'), original.press('Enter')]);
	await expect(account).toHaveAccessibleName('Account manager for Your profile');
	await page.locator('#files button.file-name').first().click();
	await expect(editable).toContainText('Workshop draft remains.');
});
