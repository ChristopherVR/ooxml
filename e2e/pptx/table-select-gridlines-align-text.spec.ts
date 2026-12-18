/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * Home > Align Text, Table Layout > Select and Table Layout > View Gridlines, run identically
 * against every framework demo. The unit tests (`align-text-gallery.test.ts`,
 * `table-layout-commands.test.ts`) pin the edits; this pins the wiring of each binding: the
 * gallery pick reaching the document (or, for Select and View Gridlines, the viewer only).
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { selectTableCell } from './support/context-menu';
import { fixture, loadDeck, ribbon } from './support/deck';
import { selectRibbonTab } from './support/render-ready';
import { SHOW_STAGE, startPresenting } from './support/show';

test.use({ viewport: { width: 1440, height: 900 } });

const table = (page: Page): Locator =>
	page.locator('[aria-roledescription="slide"]').first().locator('table').first();

const cellAt = (page: Page, row: number, column: number): Locator =>
	table(page).locator('tr').nth(row).locator('td').nth(column);

const control = (page: Page, id: string): Locator =>
	ribbon(page).locator(`[data-ribbon-control="${id}"] button`).first();

const pick = async (page: Page, id: string, item: string): Promise<void> => {
	await control(page, id).click();
	await page.locator(`[data-ribbon-gallery-popup] [data-gallery-item="${item}"]:visible`).click();
};

async function openTable(page: Page, row = 1, column = 1): Promise<void> {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, row, column));
}

const style = (cell: Locator, property: 'verticalAlign' | 'textAlign' | 'outlineStyle') =>
	cell.evaluate((node, name) => getComputedStyle(node)[name], property);

test('Home > Paragraph keeps Align Text on its second row without widening the group', async ({
	page,
}) => {
	await openTable(page);
	await selectRibbonTab(page, 'Home');
	const box = async (name: string) =>
		(await ribbon(page).locator(`[data-ribbon-control="home.paragraph.${name}"]`).boundingBox())!;
	const rows = await Promise.all(
		['bullets', 'lineSpacing', 'alignLeft', 'columns', 'alignText'].map(box),
	);
	const [bullets, spacing, left, columns, alignText] = rows.map((row) => row.y + row.height / 2);
	expect(Math.abs(bullets! - spacing!)).toBeLessThan(4);
	expect(left!).toBeGreaterThan(bullets! + 10);
	expect(Math.abs(left! - columns!)).toBeLessThan(4);
	expect(Math.abs(left! - alignText!)).toBeLessThan(4);
	// CI's wider interface font collapses the Drawing group when this strip grows.
	expect(rows[4]!.x + rows[4]!.width - rows[2]!.x).toBeLessThanOrEqual(197);
});

test('Home > Align Text anchors the text of the selected cell, and marks the current anchor', async ({
	page,
}) => {
	await openTable(page);
	await selectRibbonTab(page, 'Home');
	await pick(page, 'home.paragraph.alignText', 'bottom');
	await expect.poll(() => style(cellAt(page, 1, 1), 'verticalAlign')).toBe('bottom');
	await expect.poll(() => style(cellAt(page, 0, 0), 'verticalAlign')).not.toBe('bottom');
	await pick(page, 'home.paragraph.alignText', 'middleCentered');
	await expect.poll(() => style(cellAt(page, 1, 1), 'verticalAlign')).toBe('middle');
	await control(page, 'home.paragraph.alignText').click();
	await expect(
		page.locator(
			'[data-ribbon-gallery-popup] [data-gallery-item="middleCentered"][aria-pressed="true"]:visible',
		),
	).toBeVisible();
	await page.keyboard.press('Escape');
	// One pick is one undo step.
	await page.getByRole('button', { name: 'Undo', exact: true }).first().click();
	await expect.poll(() => style(cellAt(page, 1, 1), 'verticalAlign')).toBe('bottom');
});

test('Table Layout > Select makes the row the selection the other commands act on', async ({
	page,
}) => {
	await openTable(page);
	await page.locator('[data-ribbon-contextual-tab="tableLayout"]').first().click();
	await pick(page, 'tableLayout.table.select', 'row');
	await control(page, 'tableLayout.alignment.alignRight').click();
	const row = table(page).locator('tr').nth(1).locator('td');
	const count = await row.count();
	for (let column = 0; column < count; column += 1) {
		await expect.poll(() => style(row.nth(column), 'textAlign')).toMatch(/right|end/u);
	}
	await expect.poll(() => style(cellAt(page, 0, 0), 'textAlign')).not.toMatch(/right|end/u);
});

test('Table Layout > Select Column and Select Table cover their cells', async ({ page }) => {
	await openTable(page);
	await page.locator('[data-ribbon-contextual-tab="tableLayout"]').first().click();
	await pick(page, 'tableLayout.table.select', 'column');
	await control(page, 'tableLayout.alignment.alignCenter').click();
	const rows = await table(page).locator('tr').count();
	for (let r = 0; r < rows; r += 1) {
		await expect.poll(() => style(cellAt(page, r, 1), 'textAlign')).toBe('center');
	}
	await pick(page, 'tableLayout.table.select', 'table');
	await control(page, 'tableLayout.alignment.alignLeft').click();
	await expect.poll(() => style(cellAt(page, 0, 0), 'textAlign')).toMatch(/left|start/u);
	await expect.poll(() => style(cellAt(page, rows - 1, 1), 'textAlign')).toMatch(/left|start/u);
});

test('Table Layout > View Gridlines is a view preference: pressed, drawn, no undo step', async ({
	page,
}) => {
	await openTable(page);
	await page.locator('[data-ribbon-contextual-tab="tableLayout"]').first().click();
	const button = control(page, 'tableLayout.table.viewGridlines');
	const undo = page.getByRole('button', { name: 'Undo', exact: true }).first();
	const undoWasDisabled = await undo.isDisabled();
	await expect(button).toBeEnabled();
	await expect(button).not.toHaveAttribute('aria-pressed', 'true');
	await expect.poll(() => style(cellAt(page, 0, 0), 'outlineStyle')).not.toBe('dashed');
	await button.click();
	await expect(button).toHaveAttribute('aria-pressed', 'true');
	await expect.poll(() => style(cellAt(page, 0, 0), 'outlineStyle')).toBe('dashed');
	await expect(page.locator('[data-pptx-table-gridlines="on"]')).toHaveCount(1);
	expect(await undo.isDisabled()).toBe(undoWasDisabled);
	await button.click();
	await expect(button).toHaveAttribute('aria-pressed', 'false');
	await expect.poll(() => style(cellAt(page, 0, 0), 'outlineStyle')).not.toBe('dashed');
});

test('Table Layout > View Gridlines never reaches the slide show', async ({ page }) => {
	await openTable(page);
	await page.locator('[data-ribbon-contextual-tab="tableLayout"]').first().click();
	await control(page, 'tableLayout.table.viewGridlines').click();
	await expect.poll(() => style(cellAt(page, 0, 0), 'outlineStyle')).toBe('dashed');
	await startPresenting(page);
	const shown = page.locator(`${SHOW_STAGE} table td`);
	await expect(shown.first()).toBeVisible();
	const outlines = await shown.evaluateAll((cells) =>
		cells.map((cell) => getComputedStyle(cell).outlineStyle),
	);
	expect(outlines).not.toContain('dashed');
});
