import { expect, test, type Page } from '@playwright/test';
import { buildBasicWorkbook } from '../../src/core/vba/test-support/basic-package';
import {
	editor,
	FRAMEWORKS,
	grid,
	goToCell,
	landingFileInput,
	openLanding,
	pageErrors,
} from './helpers';

async function openPicker(page: Page) {
	await goToCell(page, 'A1');
	await page.keyboard.press('Alt+F8');
	const picker = editor(page).locator('office-ui-vba-basic-picker');
	await expect(picker).toHaveCount(1);
	await expect(picker.getByRole('dialog')).toBeVisible();
	return picker;
}

for (const framework of FRAMEWORKS)
	test(`${framework}: Calc runs only the selected Basic modules with fresh consent`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: 'Report.ods',
			mimeType: 'application/vnd.oasis.opendocument.spreadsheet',
			buffer: Buffer.from(await buildBasicWorkbook()),
		});
		await expect(grid(page)).toBeVisible();
		const host = editor(page);
		const macros = host.locator('office-ui-vba-macros-dialog');
		const value = () =>
			host.evaluate((node) => {
				const w = (
					node as unknown as {
						workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
					}
				).workbook;
				return w.sheets[0]!.rows.get(1)?.get(1)?.value ?? null;
			});
		await expect(host.locator('office-ui-vba-trust-bar')).toHaveCount(0);
		const first = await openPicker(page);
		const next = first.getByRole('button', { name: 'Continue' });
		await expect(next).toBeDisabled();
		await first.getByRole('checkbox', { name: 'Standard.Entry' }).check();
		await expect(first.getByRole('checkbox', { name: 'Reports.Helpers' })).not.toBeChecked();
		await next.click();
		const run = macros.getByRole('button', { name: 'Run', exact: true });
		const enable = macros.getByRole('button', { name: 'Enable Content' });
		await expect(macros.getByRole('listbox').getByRole('option')).toHaveCount(1);
		await macros.getByRole('option', { name: /WriteName/ }).click();
		await expect(run).toBeDisabled();
		await enable.click();
		expect(await value()).toBeNull();
		await run.click();
		await expect.poll(value).toBe('Hello Calc');
		const second = await openPicker(page);
		await second.getByRole('checkbox', { name: 'Standard.Entry' }).uncheck();
		await second.getByRole('checkbox', { name: 'Reports.Helpers' }).check();
		await second.getByRole('button', { name: 'Continue' }).click();
		await expect(macros.getByRole('listbox').getByRole('option')).toHaveCount(1);
		await macros.getByRole('option', { name: /WriteFromVba/ }).click();
		await expect(run).toBeDisabled();
		await enable.click();
		expect(await value()).toBe('Hello Calc');
		await run.click();
		await expect.poll(value).toBe('Hello VBA');
		expect(errors).toEqual([]);
	});
