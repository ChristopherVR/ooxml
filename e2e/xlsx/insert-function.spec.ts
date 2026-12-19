import { expect, test } from '@playwright/test';
import { editor, formulaBar, FRAMEWORKS, newWorkbook } from './helpers';

for (const framework of FRAMEWORKS) {
	test(`${framework}: Insert Function no longer points to an option after an empty search`, async ({
		page,
	}) => {
		await newWorkbook(page, framework);
		await formulaBar(page).getByRole('button', { name: 'Insert Function', exact: true }).click();
		const dialog = editor(page).locator('[data-dialog="insert-function"]');
		const search = dialog.getByRole('textbox', { name: 'Search for a function:' });
		const list = dialog.getByRole('listbox', { name: 'Select a function:' });
		const active = () => list.getAttribute('aria-activedescendant');
		const option = (name: string) =>
			list.getByRole('option', { name, exact: true, selected: true });
		const run = async (query: string) => {
			await search.fill(query);
			await search.press('Enter');
		};

		await run('VLOOKUP');
		await expect(option('VLOOKUP')).toBeVisible();
		expect(await active()).toBe(await option('VLOOKUP').getAttribute('id'));

		await run('no-such-function-9w3');
		await expect(list.getByRole('option')).toHaveCount(0);
		expect(await active()).toBeNull();
		await list.press('Enter');
		await expect(dialog).toBeVisible();

		await run('XLOOKUP');
		await expect(option('XLOOKUP')).toBeVisible();
		expect(await active()).toBe(await option('XLOOKUP').getAttribute('id'));
		await list.press('Enter');
		await expect(dialog).toBeHidden();
	});
}
