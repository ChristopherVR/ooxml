import { expect, test, type Page } from '@playwright/test';
import { buildFormWorkbook } from '../../src/core/vba/test-support/form-workbook';
import {
	editor,
	FRAMEWORKS,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
	goToCell,
} from './helpers';

function valueAtB2(page: Page) {
	return editor(page).evaluate((node) => {
		const { workbook } = node as unknown as {
			workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
		};
		return workbook.sheets[0]!.rows.get(1)?.get(1)?.value ?? null;
	});
}

for (const framework of FRAMEWORKS)
	test(`${framework}: Excel UserForm edits the open workbook through the sandbox`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: 'Contacts.xlsm',
			mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
			buffer: Buffer.from(await buildFormWorkbook({ modal: true })),
		});
		await expect(grid(page)).toBeVisible();
		const host = editor(page);
		const form = host.locator('office-ui-vba-user-form dialog');
		await expect(form).toHaveCount(0);
		await host
			.locator('office-ui-vba-trust-bar')
			.getByRole('button', { name: 'Enable Content' })
			.click();
		await expect(form).toHaveCount(0);
		const show = async () => {
			await goToCell(page, 'A1');
			await page.keyboard.press('Alt+F8');
			const macros = host.locator('office-ui-vba-macros-dialog');
			await macros.getByRole('option', { name: /ShowForm/ }).click();
			await macros.getByRole('button', { name: 'Run', exact: true }).click();
			await expect(form).toBeVisible();
		};
		await show();
		await expect(form.getByRole('heading')).toHaveText('Contact details');
		const field = form.getByRole('textbox', { name: 'Entry' });
		await expect(field).toHaveValue('Guest');
		await field.fill('Taylor');
		await form.getByRole('checkbox', { name: 'Ready' }).check();
		await form.getByRole('button', { name: 'Save' }).click();
		await expect.poll(() => valueAtB2(page)).toBe('Taylor');
		await expect(form).toHaveCount(0);
		await show();
		await expect(field).toHaveValue('Taylor');
		await page.keyboard.press('Escape');
		await expect(form).toHaveCount(0);
		expect(await valueAtB2(page)).toBe('Taylor');
		expect(errors).toEqual([]);
	});
