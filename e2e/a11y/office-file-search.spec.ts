import { wordDocument } from './support/fixtures';
import { expect, openHome, test } from './support/suite';

test('file search ignores surrounding whitespace without changing the typed query', async ({
	page,
}) => {
	await openHome(page);
	const name = 'Board  minutes.docx';
	await page.locator('#file-input').setInputFiles({ ...(await wordDocument()), name });
	await expect(page.getByRole('tab', { name })).toBeVisible({ timeout: 60_000 });
	await page.locator('#tabs [data-home]').click();
	const search = page.getByRole('searchbox', { name: 'Search files' });
	const file = page.locator('#files .file-name strong', { hasText: name });

	await search.fill('   BOard  Min   ');
	await expect(page.locator('#library-title')).toContainText('Results for');
	await expect(file).toBeVisible();
	await expect(page.locator('#library-title')).toHaveText('Results for “BOard  Min”');
	await expect(search).toHaveValue('   BOard  Min   ');

	await search.fill('Board Min');
	await expect(page.locator('#empty-title')).toHaveText('No matching files');
	await expect(file).toHaveCount(0);

	await search.fill('   ');
	await expect(page.locator('#library-title')).toHaveText('Your documents');
	await expect(file).toBeVisible();
	await expect(page.locator('#create-section')).toBeVisible();
	await expect(search).toHaveValue('   ');
});
