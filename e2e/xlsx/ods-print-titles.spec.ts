import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { editor, goToCell, newWorkbook, pageErrors, ribbon, typeInActiveCell } from './helpers';

test('keeps repeated rows and columns after saving and reopening an ODS copy', async ({ page }) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await typeInActiveCell(page, 'Print title');
	await goToCell(page, 'D10');
	await typeInActiveCell(page, 'Last');
	const setup = async () => {
		await ribbon(page).getByRole('tab', { name: 'Page Layout', exact: true }).click();
		await ribbon(page).locator('[data-command="page.setup"]').first().click();
		const dialog = editor(page).locator('[data-dialog="page-setup"]');
		await dialog.getByRole('tab', { name: 'Sheet', exact: true }).click();
		return dialog;
	};
	const source = await setup();
	await source.getByLabel('Rows to repeat at top', { exact: true }).fill('$1:$2');
	await source.getByLabel('Columns to repeat at left', { exact: true }).fill('$A:$B');
	await source.getByRole('button', { name: 'OK', exact: true }).click();

	const pending = page.waitForEvent('download');
	await editor(page).evaluate((node) => {
		void (node as unknown as { download(name: string): Promise<void> }).download('PrintTitles.ods');
	});
	const file = await pending;
	expect(file.suggestedFilename()).toBe('PrintTitles.ods');
	await editor(page).evaluate(
		async (node, data) =>
			(node as unknown as { load(bytes: Uint8Array, name: string): Promise<void> }).load(
				new Uint8Array(data),
				'PrintTitles.ods',
			),
		[...(await readFile(await file.path()))],
	);
	const reopened = await setup();
	await expect(reopened.getByLabel('Rows to repeat at top', { exact: true })).toHaveValue('$1:$2');
	await expect(reopened.getByLabel('Columns to repeat at left', { exact: true })).toHaveValue(
		'$A:$B',
	);
	expect(errors).toEqual([]);
});
