/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * File > Options > Customize Ribbon in every binding: the shared customizer orders, names and hides
 * the tabs, Cancel takes the edits back, OK keeps them for the next session and Reset undoes them.
 */
import { expect, test } from '@playwright/test';

import { loadDeck, ribbon, SAMPLE_DECK } from './support/deck';
import { openOptionsDialog, optionsAction, optionsCategory } from './support/settings-dialog';

test.use({ viewport: { width: 1440, height: 900 } });

test('Customize Ribbon orders, names, keeps and resets the tabs', async ({ page }) => {
	await page.goto('/');
	await loadDeck(page, SAMPLE_DECK);
	const tabs = ribbon(page).getByRole('tab');
	const customizer = page.locator('office-ui-ribbon-customizer');
	const open = async () => {
		const dialog = await openOptionsDialog(page, ['Options']);
		await optionsCategory(dialog, 'Customize Ribbon').click();
		return dialog;
	};
	const edit = async () => {
		await customizer.getByRole('button', { name: 'Move Insert up' }).click();
		await customizer.getByRole('button', { name: 'Rename Insert' }).click();
		await customizer.getByRole('textbox').fill('Add');
		await customizer.getByRole('textbox').press('Enter');
		await customizer.getByRole('checkbox', { name: 'Review' }).uncheck();
	};

	let dialog = await open();
	await edit();
	await expect(tabs.nth(1)).toHaveText('Add');
	await optionsAction(dialog, 'Cancel').click();
	await expect(tabs.nth(1)).toHaveText('Home');
	await expect(tabs.filter({ hasText: 'Review' })).toHaveCount(1);

	dialog = await open();
	await edit();
	await optionsAction(dialog, 'OK').click();
	await page.reload();
	await expect(tabs.nth(0)).toHaveText('File');
	await expect(tabs.nth(1)).toHaveText('Add');
	await expect(tabs.filter({ hasText: 'Review' })).toHaveCount(0);

	dialog = await open();
	await customizer.getByRole('button', { name: 'Reset all customizations' }).click();
	await optionsAction(dialog, 'OK').click();
	await expect(tabs.nth(1)).toHaveText('Home');
	await expect(tabs.filter({ hasText: 'Review' })).toHaveCount(1);
});
