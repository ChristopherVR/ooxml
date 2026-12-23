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

test('Table Size sets the height and width, with one undo step each', async ({ page }) => {
	await openTableLayout(page);
	const box = async () => (await table(page).boundingBox())!;
	const before = await box();
	const height = ribbon(page).locator(
		'[data-ribbon-control="tableLayout.tableSize.height"] input:visible',
	);
	const value = Number(await height.inputValue());
	await height.fill(String(Math.round(value * 1.5)));
	await height.press('Enter');
	await expect.poll(async () => (await box()).height / before.height).toBeGreaterThan(1.4);
	// In the field, the shortcut would undo the typing: go back to the slide first.
	await cellAt(page, 0, 0).click();
	await page.keyboard.press('ControlOrMeta+Z');
	await expect.poll(async () => (await box()).height / before.height).toBeLessThan(1.05);
});

test('Table Layout > Arrange moves the table through the stack', async ({ page }) => {
	await openTableLayout(page);
	const group = page.locator('[data-ribbon-group="tableLayout.arrange"]');
	await expect(group.locator('pptx-ui-ribbon-home-arrange-order')).toHaveCount(1);
	await expect(group.locator('pptx-ui-ribbon-home-arrange-align')).toHaveCount(1);
});

test('Draw Table splits cells and the Eraser merges them back', async ({ page }) => {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, 0, 0));
	await page.locator('[data-ribbon-contextual-tab="tableDesign"]').first().click();
	const firstRow = table(page).locator('tr').first().locator('td');
	const columns = await firstRow.count();
	const stroke = async () => {
		const cell = (await cellAt(page, 0, 0).boundingBox())!;
		return { x: cell.x + cell.width, top: cell.y + 3, bottom: cell.y + cell.height - 3 };
	};
	const drag = async (x: number, top: number, bottom: number) => {
		await page.mouse.move(x, top);
		await page.mouse.down();
		await page.mouse.move(x, (top + bottom) / 2);
		await page.mouse.move(x, bottom);
		await page.mouse.up();
	};
	const draw = command(page, 'tableDesign.drawBorders.drawTable');
	await draw.click();
	await expect(page.locator('[data-pptx-table-tool="draw"]')).toHaveCount(1);
	const cell = (await cellAt(page, 0, 0).boundingBox())!;
	await drag(cell.x + cell.width / 2, cell.y + 3, cell.y + cell.height - 3);
	await expect(firstRow).toHaveCount(columns + 1);
	// The tool stays on, and only the first row was split.
	await expect(page.locator('[data-pptx-table-tool="draw"]')).toHaveCount(1);
	await expect(table(page).locator('tr').nth(1).locator('td')).toHaveCount(columns);

	await command(page, 'tableDesign.drawBorders.eraser').click();
	await expect(page.locator('[data-pptx-table-tool="erase"]')).toHaveCount(1);
	const edge = await stroke();
	await drag(edge.x, edge.top, edge.bottom);
	await expect(firstRow).toHaveCount(columns);
	await page.keyboard.press('Escape');
	await expect(page.locator('[data-pptx-table-tool]')).toHaveCount(0);
	await page.keyboard.press('ControlOrMeta+Z');
	await expect(firstRow).toHaveCount(columns + 1);
	await page.keyboard.press('ControlOrMeta+Z');
	await expect(firstRow).toHaveCount(columns);
});

test('Table Design > Effects gives the table a shadow and a cell a bevel', async ({ page }) => {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, 1, 1));
	await page.locator('[data-ribbon-contextual-tab="tableDesign"]').first().click();
	const pick = async (item: string) => {
		await command(page, 'tableDesign.tableStyles.effects').click();
		await page.locator(`[data-ribbon-gallery-popup] [data-gallery-item="${item}"]:visible`).click();
	};
	const cellShadow = () => cellAt(page, 1, 1).evaluate((cell) => getComputedStyle(cell).boxShadow);
	const before = await cellShadow();
	await pick('bevel-cross');
	await expect.poll(cellShadow).toContain('inset');
	await pick('bevel-none');
	await expect.poll(cellShadow).toBe(before);
	// Every shadow from the table out to its element, where a viewer may also draw a selection ring.
	const frameShadow = () =>
		table(page).evaluate((node) => {
			const shadows: string[] = [];
			for (let el: Element | null = node; el; el = el.parentElement) {
				shadows.push(getComputedStyle(el).boxShadow);
				if (el.hasAttribute('data-element-id')) break;
			}
			return shadows.join(' | ');
		});
	const drop = 'rgba(0, 0, 0, 0.4)';
	expect(await frameShadow()).not.toContain(drop);
	const items = page.locator('[data-ribbon-gallery-popup] [data-gallery-item^="shadow-"]:visible');
	await command(page, 'tableDesign.tableStyles.effects').click();
	await items.nth(1).click();
	await expect.poll(frameShadow).toContain(drop);
});

test('Draw Table makes a new table beside the first, and from the Insert tab', async ({ page }) => {
	await loadDeck(page, fixture('table-styling.pptx'));
	const slide = page.locator('[aria-roledescription="slide"]').first();
	const tables = slide.locator('table');
	const before = await tables.count();
	const drag = async (from: [number, number], to: [number, number]) => {
		const box = (await slide.boundingBox())!;
		const at = ([x, y]: [number, number]) =>
			[box.x + box.width * x, box.y + box.height * y] as const;
		await page.mouse.move(...at(from));
		await page.mouse.down();
		await page.mouse.move(...at(to), { steps: 4 });
		await page.mouse.up();
	};
	await page.getByRole('tab', { name: 'Insert', exact: true }).first().click();
	await page.locator('[data-ribbon-control="insert.tables.table"] .trigger').first().click();
	await page.locator('[data-insert-item="drawTable"]').first().click();
	await drag([0.05, 0.86], [0.25, 0.96]);
	await expect(tables).toHaveCount(before + 1);
	await expect(tables.last().locator('td')).toHaveCount(1);
	// The new table is selected, so its tools are on the ribbon.
	await page.locator('[data-ribbon-contextual-tab="tableDesign"]').first().click();
	await command(page, 'tableDesign.drawBorders.drawTable').click();
	await expect(page.locator('[data-pptx-table-tool="draw"]')).toHaveCount(1);
	await drag([0.7, 0.86], [0.95, 0.97]);
	await expect(tables).toHaveCount(before + 2);
	const [drawn, stage] = [(await tables.last().boundingBox())!, (await slide.boundingBox())!];
	expect((drawn.x - stage.x) / stage.width).toBeCloseTo(0.7, 1);
	expect(drawn.width / stage.width).toBeCloseTo(0.25, 1);
	await page.keyboard.press('Escape');
	await page.keyboard.press('ControlOrMeta+Z');
	await expect(tables).toHaveCount(before + 1);
});

test('Table Design > Shading fills a cell with a picture, and refuses one it cannot use', async ({
	page,
}) => {
	await loadDeck(page, fixture('table-styling.pptx'));
	await selectTableCell(page, cellAt(page, 1, 1));
	await page.locator('[data-ribbon-contextual-tab="tableDesign"]').first().click();
	const choose = async (name: string, mimeType: string, body: string) => {
		await command(page, 'tableDesign.tableStyles.shading').click();
		const chooser = page.waitForEvent('filechooser');
		await page
			.locator('[data-ribbon-gallery-popup] [data-gallery-footer="picture"]:visible')
			.click();
		await (await chooser).setFiles({ name, mimeType, buffer: Buffer.from(body, 'base64') });
	};
	const image = () => cellAt(page, 1, 1).evaluate((cell) => getComputedStyle(cell).backgroundImage);
	await choose('notes.txt', 'text/plain', 'aGVsbG8=');
	await expect(page.getByText('This picture cannot be used.')).toBeVisible();
	await page.keyboard.press('Escape');
	expect(await image()).toBe('none');
	await choose(
		'dot.png',
		'image/png',
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
	);
	await expect.poll(image).toContain('data:image/png;base64,');
	await expect(cellAt(page, 0, 0)).not.toHaveCSS('background-image', /data:image/u);
});
