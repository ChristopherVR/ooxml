import { expect, test } from '@playwright/test';
import { loadXlsx, type Workbook } from 'ooxml-core/xlsx';
import { openFixture } from './fixture-files';
import { editor, FRAMEWORKS, pageErrors, ribbon, sheetTabs } from './helpers';

interface SortEditor extends HTMLElement {
	workbook: Workbook;
	select(ref: string): void;
	undo(): void;
	saveBytes(): Promise<Uint8Array>;
}

// `excel-sort-colors.xlsx` (scripts/office/xlsx/record-xlsx-sort-colors.ps1): the `Data` sheet is
// unsorted; Excel 16 put rows 1, 4 and 8 (the red fills of column B) on top, the rest in order.
const EXCEL_RED_ON_TOP = [1, 4, 8, 2, 3, 5, 6, 7, 9, 10, 11, 12];
const ids = (node: Element) => {
	const sheet = (node as SortEditor).workbook.sheets[0]!;
	return Array.from({ length: 12 }, (_v, i) => sheet.rows.get(i + 1)?.get(0)?.value);
};

for (const framework of FRAMEWORKS) {
	test(`${framework}: Data > Sort on cell colour puts the colour on top as Excel does`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openFixture(page, framework, 'excel-sort-colors.xlsx');
		await sheetTabs(page).getByRole('tab', { name: 'Data', exact: true }).click();
		await editor(page).evaluate((node) => (node as SortEditor).select('B2'));
		await ribbon(page).getByRole('tab', { name: 'Data', exact: true }).click();
		await ribbon(page).locator('[data-command="data.sort-custom"]').first().click();
		const dialog = page.getByRole('dialog', { name: 'Sort' });
		await expect(dialog).toBeVisible();
		await page
			.getByRole('combobox', { name: 'Column', exact: true })
			.selectOption({ label: 'Value' });
		await page.getByRole('combobox', { name: 'Sort On', exact: true }).selectOption('cellColor');
		await page.getByRole('combobox', { name: 'Color', exact: true }).selectOption('#FF0000');
		await page.getByRole('combobox', { name: 'Order', exact: true }).selectOption('top');
		await page.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();
		expect(await editor(page).evaluate(ids)).toEqual(EXCEL_RED_ON_TOP);

		const bytes = await editor(page).evaluate(async (node) =>
			Array.from(await (node as SortEditor).saveBytes()),
		);
		const saved = (await loadXlsx(new Uint8Array(bytes))).sheets[0]!.sortState;
		expect(saved?.conditions).toEqual([
			expect.objectContaining({ sortBy: 'cellColor', style: expect.anything() }),
		]);

		await editor(page).evaluate((node) => (node as SortEditor).undo());
		expect(await editor(page).evaluate(ids)).toEqual(Array.from({ length: 12 }, (_v, i) => i + 1));
		expect(errors).toEqual([]);
	});
}
