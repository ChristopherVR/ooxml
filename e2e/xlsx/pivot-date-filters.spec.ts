import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, test, type Page } from '@playwright/test';
import { editor, goToCell, newWorkbook } from './helpers';
import { clickPivotAnalyzeCommand } from './pivot-commands';

// Workbooks Excel saved with an ungrouped Date field on the rows
// (src/core/xlsx/__fixtures__/generate-excel-pivot-date-filters.ps1).
const fixture = (name: string) => [
	...readFileSync(
		resolve(process.cwd(), `../../src/core/xlsx/__fixtures__/excel-pivot-${name}.xlsx`),
	),
];

const load = (page: Page, bytes: number[], name: string) =>
	editor(page).evaluate(
		async (node, [data, file]) =>
			(node as unknown as { load(bytes: Uint8Array, name: string): Promise<void> }).load(
				new Uint8Array(data as number[]),
				file as string,
			),
		[bytes, name] as const,
	);

/** The first column of the report sheet from row 3 down, as the grid holds it. */
const column = (page: Page, count: number) =>
	editor(page).evaluate((node, rows) => {
		const sheet = (
			node as unknown as {
				workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
			}
		).workbook.sheets[0]!;
		return Array.from(
			{ length: rows },
			(_v, row) => sheet.rows.get(row + 2)?.get(0)?.value ?? null,
		);
	}, count);

const save = (page: Page) =>
	editor(page).evaluate(async (node) => [
		...new Uint8Array(
			await (await (node as unknown as { save(): Promise<Blob> }).save()).arrayBuffer(),
		),
	]);

test('filters a date field on the rows with Date Filters, then saves and reopens it', async ({
	page,
}) => {
	await newWorkbook(page);
	await load(page, fixture('date-rows'), 'dates.xlsx');
	expect(await column(page, 3)).toEqual(['Row Labels', 45245, 45280]);
	// The date items show in the field's date format.
	await expect(editor(page).getByText('11/15/2023', { exact: true }).first()).toBeVisible();
	await goToCell(page, 'A4');

	await clickPivotAnalyzeCommand(page, 'filter-field');
	const dialog = editor(page).locator('[data-dialog="pivot-field-filter"]');
	const kind = dialog.getByLabel('Date Filters', { exact: true });
	await expect(kind).toHaveValue('');
	await expect(dialog.getByLabel('Value:', { exact: true })).toBeHidden();
	await kind.selectOption('dateBetween');
	await dialog.getByLabel('Value:', { exact: true }).fill('1/1/2024');
	await dialog.getByLabel('And:', { exact: true }).fill('4/30/2024');
	await expect(dialog.getByLabel('Whole Days', { exact: true })).toBeChecked();
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	const filtered = ['Row Labels', 45296, 45336, 45350, 45391, 'Grand Total', null];
	expect(await column(page, filtered.length)).toEqual(filtered);

	await load(page, await save(page), 'filtered.xlsx');
	expect(await column(page, filtered.length)).toEqual(filtered);
	await goToCell(page, 'A4');
	await clickPivotAnalyzeCommand(page, 'filter-field');
	await expect(kind).toHaveValue('dateBetween');
	await expect(dialog.getByLabel('Value:', { exact: true })).toHaveValue('1/1/2024');
	// A period of any year replaces the comparison.
	await kind.selectOption('M2');
	await expect(dialog.getByLabel('Value:', { exact: true })).toBeHidden();
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	expect(await column(page, 4)).toEqual(['Row Labels', 45336, 45350, 'Grand Total']);
});

test('hides the items of a date group field', async ({ page }) => {
	await newWorkbook(page);
	await load(page, fixture('group-months-hidden'), 'grouped.xlsx');
	expect(await column(page, 4)).toEqual(['Row Labels', '2023', 'Nov', 'Dec']);
	await goToCell(page, 'A5');
	await clickPivotAnalyzeCommand(page, 'filter-field');
	const dialog = editor(page).locator('[data-dialog="pivot-field-filter"]');
	await dialog.getByLabel('Field:', { exact: true }).selectOption('Months (Date)');
	await expect(dialog.getByLabel('Feb', { exact: true })).not.toBeChecked();
	await dialog.getByLabel('Dec', { exact: true }).uncheck();
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	expect(await column(page, 4)).toEqual(['Row Labels', '2023', 'Nov', '2024']);
});
