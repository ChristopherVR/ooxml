/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * The Table Layout contextual tab, run identically against every framework demo.
 *
 * It appears next to Table Design when a table is selected and its commands act
 * on the selected cells: insert a row below, merge two cells and split them
 * again, align the cell text. The unit tests (`table-layout-commands.test.ts`)
 * pin the edits; this pins the wiring of the selection and the gallery path in
 * each binding.
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { selectTableCell } from './support/context-menu';
import { fixture, loadDeck, ribbon } from './support/deck';

test.use({ viewport: { width: 1440, height: 900 } });

const table = (page: Page): Locator =>
	page.locator('[aria-roledescription="slide"]').first().locator('table').first();

const cellAt = (page: Page, row: number, column: number): Locator =>
	table(page).locator('tr').nth(row).locator('td').nth(column);

const command = (page: Page, id: string): Locator =>
	ribbon(page).locator(`[data-ribbon-control="${id}"] button`).first();

async function openTableLayout(page: Page): Promise<void> {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, 0, 0));
	await page.locator('[data-ribbon-contextual-tab="tableLayout"]').first().click();
	await page.waitForTimeout(200);
}

test("Table Layout shows next to Table Design with PowerPoint's groups", async ({ page }) => {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, 0, 0));
	await expect(page.locator('[data-ribbon-contextual-tab="tableDesign"]').first()).toBeVisible();
	await page.locator('[data-ribbon-contextual-tab="tableLayout"]').first().click();
	const groups = page.locator('pptx-ui-ribbon-group[data-ribbon-group^="tableLayout."]');
	await expect
		.poll(() => groups.evaluateAll((items) => items.map((group) => group.getAttribute('label'))))
		.toEqual([
			'Table',
			'Rows & Columns',
			'Merge',
			'Cell Size',
			'Alignment',
			'Table Size',
			'Arrange',
		]);
});

test('Insert Below adds a row under the selected cell', async ({ page }) => {
	await openTableLayout(page);
	const rows = await table(page).locator('tr').count();
	await command(page, 'tableLayout.rowsColumns.insertBelow').click();
	await expect(table(page).locator('tr')).toHaveCount(rows + 1);
});

test('Merge Cells is disabled for one cell and merges a two-cell range', async ({ page }) => {
	await openTableLayout(page);
	await expect(command(page, 'tableLayout.merge.mergeCells')).toBeDisabled();
	const columns = await table(page).locator('tr').first().locator('td').count();
	await cellAt(page, 0, 1).click({ modifiers: ['Shift'] });
	await command(page, 'tableLayout.merge.mergeCells').click();
	await expect(table(page).locator('tr').first().locator('td')).toHaveCount(columns - 1);
});

test('Cell Margins sets the padding of the selected cell', async ({ page }) => {
	await openTableLayout(page);
	const padding = () => cellAt(page, 0, 0).evaluate((cell) => getComputedStyle(cell).paddingLeft);
	const pick = async (preset: string) => {
		await command(page, 'tableLayout.alignment.cellMargins').click();
		await page
			.locator(`[data-ribbon-gallery-popup] [data-gallery-item="${preset}"]:visible`)
			.click();
	};
	await pick('none');
	await expect.poll(padding).toBe('0px');
	await pick('wide');
	await expect.poll(async () => Number.parseFloat(await padding())).toBeGreaterThan(0);
});

test('Table Design > Borders draws and removes the lines of the selected cell', async ({
	page,
}) => {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, 1, 1));
	await page.locator('[data-ribbon-contextual-tab="tableDesign"]').first().click();
	const width = () =>
		cellAt(page, 1, 1).evaluate((cell) => Number.parseFloat(getComputedStyle(cell).borderTopWidth));
	const pick = async (border: string) => {
		await command(page, 'tableDesign.tableStyles.borders').click();
		await page
			.locator(`[data-ribbon-gallery-popup] [data-gallery-item="${border}"]:visible`)
			.click();
	};
	await pick('noBorder');
	await expect.poll(width).toBe(0);
	await pick('topBorder');
	await expect.poll(width).toBeGreaterThan(0);
	// Picking a drawn edge again takes it away, as in PowerPoint.
	await pick('topBorder');
	await expect.poll(width).toBe(0);
});

test('Table Design > Draw Borders sets the pen Borders draws with', async ({ page }) => {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, 1, 1));
	await page.locator('[data-ribbon-contextual-tab="tableDesign"]').first().click();
	const edge = () =>
		cellAt(page, 1, 1).evaluate((cell) => {
			const style = getComputedStyle(cell);
			return { width: Number.parseFloat(style.borderTopWidth), color: style.borderTopColor };
		});
	const pick = async (control: string, item: string) => {
		await command(page, control).click();
		await page.locator(`[data-ribbon-gallery-popup] [data-gallery-item="${item}"]:visible`).click();
	};
	await pick('tableDesign.tableStyles.borders', 'noBorder');
	await pick('tableDesign.drawBorders.penWeight', '3');
	await pick('tableDesign.drawBorders.penColor', 'standard-darkRed');
	await pick('tableDesign.tableStyles.borders', 'topBorder');
	await expect.poll(async () => (await edge()).width).toBeGreaterThanOrEqual(3);
	await expect.poll(async () => (await edge()).color).toBe('rgb(192, 0, 0)');
});

test('Table Design > Shading fills and clears the selected cell', async ({ page }) => {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, 1, 1));
	await page.locator('[data-ribbon-contextual-tab="tableDesign"]').first().click();
	const fill = () => cellAt(page, 1, 1).evaluate((cell) => getComputedStyle(cell).backgroundColor);
	await command(page, 'tableDesign.tableStyles.shading').click();
	await page
		.locator('[data-ribbon-gallery-popup] [data-gallery-item="standard-darkRed"]:visible')
		.click();
	await expect.poll(fill).toBe('rgb(192, 0, 0)');
	await command(page, 'tableDesign.tableStyles.shading').click();
	await page.locator('[data-ribbon-gallery-popup] [data-gallery-footer="noFill"]:visible').click();
	await expect.poll(fill).toBe('rgba(0, 0, 0, 0)');
	// More Fill Colors: the browser's colour dialog cannot be driven, so answer it as it would.
	await command(page, 'tableDesign.tableStyles.shading').click();
	await page
		.locator('[data-ribbon-gallery-popup] [data-gallery-footer="moreColors"]:visible')
		.evaluate((button) => {
			const input = button.closest('[data-office-gallery]')?.querySelector('input[type="color"]');
			if (input instanceof HTMLInputElement) input.click = () => {};
			(button as HTMLButtonElement).click();
			if (input instanceof HTMLInputElement) {
				input.value = '#3a7bd5';
				input.dispatchEvent(new Event('change'));
			}
		});
	await expect.poll(fill).toBe('rgb(58, 123, 213)');
	// The custom colour joins Recent Colors.
	await command(page, 'tableDesign.tableStyles.shading').click();
	await expect(
		page.locator('[data-ribbon-gallery-popup] [data-gallery-item="recent-3a7bd5"]:visible'),
	).toBeVisible();
	await page.keyboard.press('Escape');
});

test('Table Size and Select stay disabled with a reason', async ({ page }) => {
	await openTableLayout(page);
	for (const id of ['tableLayout.tableSize.size', 'tableLayout.table.select']) {
		const button = command(page, id);
		await expect(button).toBeDisabled();
		await expect(button).toHaveAttribute('title', /.+/u);
	}
});
