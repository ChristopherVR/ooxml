import { expect, openHome, test } from './support/suite';

for (const problem of ['error', 'abort', 'decode'] as const) {
	test(
		'a failed profile photo ' + problem + ' preserves the current photo and can retry',
		async ({ page }) => {
			await openHome(page);
			const account = page.locator('#profile-toggle');
			await account.click();
			await page.getByRole('button', { name: 'View my profile', exact: true }).click();
			const dialog = page.getByRole('dialog', { name: 'My profile', exact: true });
			const photoInput = dialog.getByLabel('Change photo', { exact: true });
			const photoAlert = dialog.getByRole('alert');
			const feedback = dialog.locator('.form-error');
			const save = dialog.getByRole('button', { name: 'Save profile', exact: true });
			const name = dialog.getByRole('textbox', { name: 'Display name', exact: true });
			const preview = dialog.locator('#photo-preview img');
			const png = async (color: string) =>
				Buffer.from(
					await page.evaluate((fill) => {
						const canvas = document.createElement('canvas');
						canvas.width = canvas.height = 2;
						const context = canvas.getContext('2d');
						if (!context) throw new Error('Cannot make the synthetic photo');
						context.fillStyle = fill;
						context.fillRect(0, 0, 2, 2);
						return canvas.toDataURL('image/png').split(',')[1]!;
					}, color),
					'base64',
				);

			const nextPhoto = await png('#553399');
			await photoInput.setInputFiles({
				name: 'first.png',
				mimeType: 'image/png',
				buffer: await png('#135724'),
			});
			await expect(preview).toHaveAttribute('src', /^data:image\/png;base64,/);
			const previousPreview = (await preview.getAttribute('src'))!;
			await photoInput.setInputFiles([]);
			await expect(feedback).toBeEmpty();
			await name.fill('Synthetic reviewer');

			if (problem !== 'decode') {
				await page.evaluate((type) => {
					const read = FileReader.prototype.readAsDataURL;
					FileReader.prototype.readAsDataURL = function () {
						FileReader.prototype.readAsDataURL = read;
						queueMicrotask(() => this.dispatchEvent(new ProgressEvent(type)));
					};
				}, problem);
			}
			await photoInput.setInputFiles({
				name: 'replacement.png',
				mimeType: 'image/png',
				buffer: problem === 'decode' ? Buffer.from('not an image') : nextPhoto,
			});
			await expect(photoAlert).toHaveText(
				'Could not read the photo. Try again with a PNG, JPEG or WebP up to 8 MB.',
			);
			await expect(dialog).toBeVisible();
			await expect(preview).toHaveAttribute('src', previousPreview);
			await expect(name).toHaveValue('Synthetic reviewer');
			await expect(save).toBeEnabled();
			await expect(page.getByRole('region', { name: 'Office errors' })).toBeHidden();

			await photoInput.setInputFiles({
				name: 'replacement.png',
				mimeType: 'image/png',
				buffer: nextPhoto,
			});
			await expect(preview).not.toHaveAttribute('src', previousPreview);
			await expect(feedback).toBeEmpty();
			const nextPreview = (await preview.getAttribute('src'))!;
			await save.click();
			await expect(dialog).toBeHidden();
			await expect(account).toHaveAccessibleName('Account manager for Synthetic reviewer');
			await page.reload();
			await expect(account.locator('img')).toHaveAttribute('src', nextPreview);
		},
	);
}
