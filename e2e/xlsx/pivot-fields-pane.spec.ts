import { expect, test, type Locator, type Page } from '@playwright/test';
import { createEditSession, createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import {
	FRAMEWORKS,
	clickRibbonControl,
	editor,
	goToCell,
	grid,
	openLanding,
	pageErrors,
	ribbon,
} from './helpers';

/** Source data in A1:D4 and a report on Category and Amount at G1. */
async function pivotWorkbook(): Promise<Buffer> {
	const book = createWorkbook();
	const session = createEditSession(book);
	[
		['Category', 'Region', 'Amount', 'Units'],
		['Fruit', 'East', 10, 1],
		['Fruit', 'West', 20, 2],
		['Veg', 'East', 5, 3],
	].forEach((line, r) => line.forEach((v, c) => session.setCellInput(0, r, c, String(v))));
	session.createPivotTable(
		0,
		{ row: 0, col: 6 },
		{ source: 'A1:D4', rowField: 'Category', valueField: 'Amount', layout: 'compact' },
	);
	return Buffer.from(await saveXlsx(book));
}

async function open(page: Page, framework: string) {
	await openLanding(page, framework);
	await page.locator('#landing-file').setInputFiles({
		name: 'pivot.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: await pivotWorkbook(),
	});
	await expect(grid(page)).toBeVisible();
}

const pane = (page: Page) => editor(page).locator('.xve-pivot-pane');
const option = (page: Page, area: string, field: string): Locator =>
	pane(page).locator(`[data-area="${area}"] [role="option"][data-field="${field}"]`);
const fields = (page: Page, area: string) =>
	pane(page)
		.locator(`[data-area="${area}"] [role="option"]`)
		.evaluateAll((nodes) => nodes.map((node) => (node as HTMLElement).dataset.field));
const check = (page: Page, field: string) =>
	pane(page).locator(`.xve-pivot-pane-field[data-field="${field}"] input`);

for (const framework of FRAMEWORKS)
	test(`${framework}: the PivotTable Fields pane follows the active cell and edits the report`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await open(page, framework);
		await expect(pane(page)).toBeHidden();
		await goToCell(page, 'G1');
		await expect(pane(page)).toBeVisible();
		await expect(pane(page)).toHaveAccessibleName('PivotTable Fields');
		expect(await fields(page, 'rows')).toEqual(['Category']);

		// Text goes to Rows and numbers to Values; each check is one undo step.
		await check(page, 'Region').check();
		expect(await fields(page, 'rows')).toEqual(['Category', 'Region']);
		await check(page, 'Units').check();
		expect(await fields(page, 'values')).toEqual(['Amount', 'Units']);
		expect(await fields(page, 'columns')).toEqual(['']);
		await editor(page).getByRole('button', { name: 'Undo' }).click();
		await expect.poll(() => fields(page, 'values')).toEqual(['Amount']);

		// Search narrows the checklist.
		await pane(page).getByRole('searchbox').fill('reg');
		await expect(pane(page).locator('.xve-pivot-pane-field')).toHaveCount(1);
		await pane(page).getByRole('searchbox').fill('');

		// The keyboard moves a field up with Alt+ArrowUp and announces it.
		await option(page, 'rows', 'Region').focus();
		await page.keyboard.press('Alt+ArrowUp');
		expect(await fields(page, 'rows')).toEqual(['Region', 'Category']);
		await expect(pane(page).getByRole('status')).toHaveText('Region is in Rows, position 1 of 2.');
		await expect(option(page, 'rows', 'Region')).toBeFocused();

		// The item menu offers the other areas.
		await page.keyboard.press('Enter');
		await editor(page).getByRole('menuitem', { name: 'Move to Column Labels' }).click();
		expect(await fields(page, 'columns')).toEqual(['Region']);

		// Drag and drop between areas.
		await option(page, 'columns', 'Region').dragTo(pane(page).locator('[data-area="filters"]'));
		expect(await fields(page, 'filters')).toEqual(['Region']);

		// Defer Layout Update applies the pending layout once.
		await pane(page).getByLabel('Defer Layout Update').check();
		await check(page, 'Units').check();
		expect(await fields(page, 'values')).toEqual(['Amount', 'Units']);
		await pane(page).getByRole('button', { name: 'Update' }).click();
		expect(await fields(page, 'values')).toEqual(['Amount', 'Units']);
		await editor(page).getByRole('button', { name: 'Undo' }).click();
		await expect.poll(() => fields(page, 'values')).toEqual(['Amount']);

		// Field List toggles the pane; the X closes it until Field List is used again.
		await pane(page).getByRole('button', { name: 'Close' }).click();
		await expect(pane(page)).toBeHidden();
		await ribbon(page).getByRole('tab', { name: 'PivotTable Analyze', exact: true }).click();
		await clickRibbonControl(page, ribbon(page).locator('[data-command="pivot.field-list"]'));
		await expect(pane(page)).toBeVisible();
		await goToCell(page, 'A1');
		await expect(pane(page)).toBeHidden();
		expect(errors).toEqual([]);
	});
