import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, test, type Page } from '@playwright/test';
import {
	clickRibbonControl,
	editor,
	formulaBarValue,
	goToCell,
	newWorkbook,
	ribbon,
} from './helpers';

// Workbooks saved by Excel 16 (src/core/xlsx/__fixtures__/generate-excel-pivot-*.ps1).
async function loadFixture(page: Page, name: string) {
	const fixture = readFileSync(
		resolve(process.cwd(), `../../src/core/xlsx/__fixtures__/excel-pivot-${name}.xlsx`),
	);
	await editor(page).evaluate(
		async (node, bytes) =>
			(node as unknown as { load(data: Uint8Array, name: string): Promise<void> }).load(
				new Uint8Array(bytes),
				'pivot.xlsx',
			),
		[...fixture],
	);
}

async function openAnalyzeCommand(page: Page, command: string) {
	await goToCell(page, 'A4');
	const tabs = ribbon(page);
	await tabs.getByRole('tab', { name: 'PivotTable Analyze' }).click();
	await clickRibbonControl(page, tabs.locator(`[data-command="${command}"]`));
}

test.beforeEach(async ({ page }) => newWorkbook(page));

test('shows an Excel Top 10 filter and changes it to the bottom items', async ({ page }) => {
	await loadFixture(page, 'filter-top-count');
	await goToCell(page, 'B7');
	await expect.poll(() => formulaBarValue(page)).toBe('98');
	await openAnalyzeCommand(page, 'pivot.condition');
	const dialog = editor(page).locator('[data-dialog="pivot-condition"]');
	await expect(dialog.getByLabel('Field:', { exact: true })).toHaveValue('Category');
	await expect(dialog.getByLabel('Filter:', { exact: true })).toHaveValue('top:count');
	await expect(dialog.getByLabel('Value:', { exact: true })).toHaveValue('3');
	await dialog.getByLabel('Filter:', { exact: true }).selectOption('bottom:count');
	await dialog.getByLabel('Value:', { exact: true }).fill('2');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await goToCell(page, 'A4');
	await expect.poll(() => formulaBarValue(page)).toBe('Fig');
	await goToCell(page, 'B6');
	await expect.poll(() => formulaBarValue(page)).toBe('15');
});

test('filters an inner row field by a value range', async ({ page }) => {
	await loadFixture(page, 'filter-inner-caption-equal');
	await openAnalyzeCommand(page, 'pivot.condition');
	const dialog = editor(page).locator('[data-dialog="pivot-condition"]');
	await dialog.getByLabel('Field:', { exact: true }).selectOption('Region');
	await expect(dialog.getByLabel('Filter:', { exact: true })).toHaveValue('captionEqual');
	await dialog.getByLabel('Filter:', { exact: true }).selectOption('valueBetween');
	await dialog.getByLabel('Value:', { exact: true }).fill('10');
	await dialog.getByLabel('And:', { exact: true }).fill('20');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	// East and West items from 10 to 20: Apple East 10, Banana East 18 and West 20, Date West 15,
	// Fig West 12.
	await goToCell(page, 'C13');
	await expect.poll(() => formulaBarValue(page)).toBe('75');
});

test('adds a calculated field to an Excel report with calculated fields', async ({ page }) => {
	await loadFixture(page, 'calc-ratio');
	await goToCell(page, 'D7');
	await expect.poll(() => formulaBarValue(page)).toBe('8.7');
	await goToCell(page, 'A4');
	await ribbon(page).getByRole('tab', { name: 'PivotTable Analyze' }).click();
	await ribbon(page).getByRole('button', { name: 'Fields, Items & Sets', exact: true }).click();
	await editor(page).getByRole('menuitem', { name: 'Calculated Field', exact: true }).click();
	const dialog = editor(page).locator('[data-dialog="pivot-calculated-field"]');
	await dialog.getByLabel('Name:', { exact: true }).fill('Double');
	await dialog.getByLabel('Formula:', { exact: true }).fill('=Amount*2');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await goToCell(page, 'E7');
	await expect.poll(() => formulaBarValue(page)).toBe('174');
});
