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

for (const errorName of ['UnknownError', 'AbortError']) {
	test(`a failed favourite-list read preserves existing stars and permits retry (${errorName})`, async ({
		page,
	}) => {
		await openHome(page);
		for (let i = 0; i < 2; i++) {
			await page.locator('[data-create="docx"]').click();
			await expect(page.locator('.document-host:not([hidden])')).toBeVisible();
			await page.locator('#tabs [data-home]').click();
		}
		const first = page.getByRole('button', {
			name: 'Add to favourites: Document 1.docx',
			exact: true,
		});
		const second = page.getByRole('button', {
			name: 'Add to favourites: Document 2.docx',
			exact: true,
		});
		const prior = page.getByRole('button', {
			name: 'Remove from favourites: Document 1.docx',
			exact: true,
		});
		await first.click();
		await expect(prior).toHaveAttribute('aria-pressed', 'true');
		const savedList = () =>
			page.evaluate(() => {
				const key = Object.keys(localStorage).find((key) => key.startsWith('suite-favourites-'));
				return key && localStorage.getItem(key);
			});
		const before = await savedList();
		expect(before).toBeTruthy();
		await page.evaluate((name) => {
			const read = Storage.prototype.getItem;
			Storage.prototype.getItem = function (key) {
				if (this === localStorage && key.startsWith('suite-favourites-')) {
					Storage.prototype.getItem = read;
					throw new DOMException('Test read interruption', name);
				}
				return read.call(this, key);
			};
		}, errorName);
		await second.click();
		await expect.poll(savedList).toBe(before);
		await expect(
			page.getByRole('region', { name: 'Office errors' }).getByRole('listitem'),
		).toHaveText('Could not save the favourite change. Try selecting the star again.');
		await page.reload();
		await expect(prior).toHaveAttribute('aria-pressed', 'true');
		await expect(second).toHaveAttribute('aria-pressed', 'false');
		await second.click();
		await page.reload();
		await expect(page.getByRole('button', { name: /^Remove from favourites:/u })).toHaveCount(2);
	});
}

test('selecting an unrefreshed star keeps the choice already made in another tab', async ({
	page,
	context,
}) => {
	await openHome(page);
	await page.locator('[data-create="docx"]').click();
	await expect(page.locator('.document-host:not([hidden])')).toBeVisible();
	await page.locator('#tabs [data-home]').click();
	const second = await context.newPage();
	await openHome(second);
	const add = /^Add to favourites:/u;
	const remove = /^Remove from favourites:/u;
	await expect(second.getByRole('button', { name: add })).toHaveAttribute('aria-pressed', 'false');
	await page.getByRole('button', { name: add }).click();
	await expect(page.getByRole('button', { name: remove })).toHaveAttribute('aria-pressed', 'true');
	await second.getByRole('button', { name: add }).click();
	await expect(second.getByRole('button', { name: remove })).toHaveAttribute(
		'aria-pressed',
		'true',
	);
	await page.reload();
	await expect(page.getByRole('button', { name: remove })).toHaveAttribute('aria-pressed', 'true');
});

test('keyboard favourite changes keep focus in the file list or announce the empty list', async ({
	page,
}) => {
	await openHome(page);
	for (let i = 0; i < 2; i++) {
		await page.locator('[data-create="docx"]').click();
		await expect(page.locator('.document-host:not([hidden])')).toBeVisible();
		await page.locator('#tabs [data-home]').click();
	}
	for (const name of ['Document 1.docx', 'Document 2.docx']) {
		await page.getByRole('button', { name: 'Add to favourites: ' + name }).press('Enter');
		await expect(
			page.getByRole('button', { name: 'Remove from favourites: ' + name }),
		).toBeFocused();
	}
	await page.getByRole('button', { name: 'Favourites', exact: true }).click();
	const stars = page.getByRole('button', { name: /^Remove from favourites:/u });
	await expect(stars).toHaveCount(2);
	await stars.first().press('Space');
	await expect(stars).toHaveCount(1);
	await expect(stars).toBeFocused();
	await stars.press('Enter');
	await expect(stars).toHaveCount(0);
	await expect(
		page.getByRole('heading', { name: 'Keep your important files close' }),
	).toBeFocused();
});
