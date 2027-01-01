import { expect, test } from '@playwright/test';
import type { Workbook } from 'ooxml-core/xlsx';
import { editor, FRAMEWORKS, grid, newWorkbook, pageErrors } from './helpers';

interface FilterEditor extends HTMLElement {
	workbook: Workbook;
	select(ref: string): void;
}

for (const framework of FRAMEWORKS) {
	test(`${framework}: custom Equals matches displayed amounts and the date picker selects a day`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await newWorkbook(page, framework);
		await editor(page).evaluate((node) => {
			const element = node as FilterEditor;
			const workbook = element.workbook;
			const sheet = workbook.sheets[0]!;
			const style = (numFmt: string) =>
				workbook.styles.push({ ...workbook.styles[0]!, numFmt }) - 1;
			const date = style('yyyy-mm-dd');
			const amounts = [10, 10, 10.01, 125, 10];
			const formats = [0, style('0.00'), style('0'), 0, style(';;;')];
			sheet.rows.set(
				0,
				new Map([
					[0, { value: 'Amount' }],
					[1, { value: 'Date' }],
				]),
			);
			amounts.forEach((value, i) => {
				sheet.rows.set(
					i + 1,
					new Map([
						[0, { value, styleId: formats[i]! }],
						[1, { value: 46023 + i, styleId: date }],
					]),
				);
			});
			sheet.autoFilter = {
				range: { start: { row: 0, col: 0 }, end: { row: amounts.length, col: 1 } },
			};
			element.workbook = workbook;
			element.select('A2');
		});
		const visible = () =>
			editor(page).evaluate((node) => {
				const sheet = (node as FilterEditor).workbook.sheets[0]!;
				return [1, 2, 3, 4, 5].filter((id) => !sheet.rowInfo.get(id)?.hidden);
			});
		const buttons = grid(page).locator('.xg-fb');
		const menu = grid(page).locator('.xg-fmenu');
		const dialog = editor(page).locator('[data-dialog="custom-autofilter"]');
		const custom = async (col: number, name: string, command = 'Equals...') => {
			await buttons.nth(col).click();
			await menu.getByRole('menuitem', { name }).click();
			await menu.getByRole('menuitem', { name: command, exact: true }).click();
		};
		const clearAmount = async () => {
			await buttons.first().click();
			await menu.getByRole('menuitem', { name: /Clear Filter From/ }).click();
			expect(await visible()).toEqual([1, 2, 3, 4, 5]);
		};
		await custom(0, 'Number Filters');
		await dialog.getByLabel('First condition').locator('input').fill('10');
		await dialog.getByLabel('Second condition').locator('select').selectOption('greaterThan');
		await dialog.getByLabel('Second condition').locator('input').fill('100');
		await dialog.locator('.xve-btn-primary').click();
		expect(await visible()).toEqual([1, 3, 4]);
		await clearAmount();
		await custom(0, 'Number Filters', 'Does Not Equal...');
		await dialog.locator('.xve-btn-primary').click();
		expect(await visible()).toEqual([1, 2, 3, 4]);
		await clearAmount();

		await custom(1, 'Date Filters');
		const day = dialog.getByLabel('First condition').locator('input[type=date]');
		await day.fill('2026-01-02');
		await dialog.locator('.xve-btn-primary').click();
		expect(await visible()).toEqual([2]);
		await custom(1, 'Date Filters');
		await expect(day).toHaveValue('2026-01-02');
		await dialog.locator('.xve-btn-primary').click();
		expect(await visible()).toEqual([2]);
		expect(errors).toEqual([]);
	});

	test(`${framework}: the AutoFilter drop-down filters by checklist, Top 10 and custom criteria`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await newWorkbook(page, framework);
		await editor(page).evaluate((node) => {
			const element = node as FilterEditor;
			const workbook = element.workbook;
			const sheet = workbook.sheets[0]!;
			[
				['Kind', 'Amount'],
				['apple', 10],
				['banana', 50],
				['apricot', 30],
				['cherry', 20],
			].forEach((values, row) =>
				sheet.rows.set(row, new Map(values.map((value, col) => [col, { value }]))),
			);
			sheet.autoFilter = { range: { start: { row: 0, col: 0 }, end: { row: 4, col: 1 } } };
			element.workbook = workbook;
			element.select('A2');
		});
		const hidden = () =>
			editor(page).evaluate((node) => {
				const sheet = (node as FilterEditor).workbook.sheets[0]!;
				return [1, 2, 3, 4].map((r) => !!sheet.rowInfo.get(r)?.hidden);
			});
		const buttons = grid(page).locator('.xg-fb');
		await expect(buttons).toHaveCount(2);

		// Value checklist: untick "banana".
		await buttons.first().click();
		const menu = grid(page).locator('.xg-fmenu');
		await expect(menu).toBeVisible();
		await menu.locator('.xg-fm-list label', { hasText: 'banana' }).locator('input').uncheck();
		await menu.locator('.xg-fm-ok').click();
		await expect(menu).toHaveCount(0);
		expect(await hidden()).toEqual([false, true, false, false]);
		await expect(buttons.first()).toHaveClass(/xg-fb-active/);

		// Text Filters > Begins With... (Custom AutoFilter dialog).
		await buttons.first().click();
		await menu.getByRole('menuitem', { name: 'Text Filters' }).click();
		await menu.getByRole('menuitem', { name: 'Begins With...' }).click();
		const dialog = editor(page).locator('[data-dialog="custom-autofilter"]');
		await dialog.getByLabel('First condition').getByRole('textbox', { name: 'Value' }).fill('ap');
		await dialog.locator('.xve-btn-primary').click();
		expect(await hidden()).toEqual([false, true, false, true]);

		// Number Filters > Top 10 on the Amount column.
		await buttons.nth(1).click();
		await menu.getByRole('menuitem', { name: 'Number Filters' }).click();
		await menu.getByRole('menuitem', { name: 'Top 10...' }).click();
		const top = editor(page).locator('[data-dialog="top10-filter"]');
		// Excel ranks Top 10 over the whole column, not only rows other filters leave visible:
		// the top two are banana (already hidden by Kind) and apricot.
		await top.locator('input[type=number]').fill('2');
		await top.locator('.xve-btn-primary').click();
		expect(await hidden()).toEqual([true, true, false, true]);

		// Clear Filter From "Amount".
		await buttons.nth(1).click();
		await menu.getByRole('menuitem', { name: /Clear Filter From/ }).click();
		expect(await hidden()).toEqual([false, true, false, true]);
		expect(errors).toEqual([]);
	});
}
