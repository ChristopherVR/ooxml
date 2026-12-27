import { expect, test, type Locator } from '@playwright/test';
import { clickInEditor, insertTableOfSize, newDocument } from './helpers';
import { savedDocument } from './saved-document';

/** The box of a cell; none is read of a page that a drag replaces while the cell is looked up. */
async function boxOf(cell: Locator) {
	for (;;) {
		const box = await cell.boundingBox();
		if (box) return box;
	}
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: a column and a row border follow the mouse`, async ({ page }) => {
		await page.setViewportSize({ width: 1500, height: 960 });
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		await insertTableOfSize(page, 3, 3);
		const editor = page.locator('docx-editor');
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
		const cells = editor.locator('.dve-print-pages .dve-print-cell');
		await expect(cells).toHaveCount(9);
		const canvas = editor.locator('.dve-canvas');
		const guide = editor.locator('.dve-table-resize-guide');
		const first = await boxOf(cells.first());
		const second = await boxOf(cells.nth(1));
		const border = first.x + first.width;
		const y = first.y + first.height / 2;

		// The handles load on the first visit to a table.
		await page.mouse.move(border - 30, y);
		await expect(async () => {
			await page.mouse.move(border - 9, y);
			await page.mouse.move(border, y);
			await expect(canvas).toHaveAttribute('data-table-resize', 'column', { timeout: 500 });
		}).toPass();

		// Escape leaves the table as it was.
		await page.mouse.down();
		await page.mouse.move(border + 60, y, { steps: 3 });
		await expect(guide).toBeVisible();
		await page.keyboard.press('Escape');
		await expect(guide).toBeHidden();
		await page.mouse.up();
		expect((await boxOf(cells.first())).width).toBeCloseTo(first.width, 0);

		await page.mouse.move(border, y);
		await page.mouse.down();
		await page.mouse.move(border + 60, y, { steps: 3 });
		await page.mouse.up();
		await expect
			.poll(async () => (await boxOf(cells.first())).width)
			.toBeCloseTo(first.width + 60, 0);
		expect((await boxOf(cells.nth(1))).width).toBeCloseTo(second.width - 60, 0);

		const bottom = first.y + first.height;
		await page.mouse.move(first.x + 30, bottom);
		await expect(canvas).toHaveAttribute('data-table-resize', 'row');
		await page.mouse.down();
		await page.mouse.move(first.x + 30, bottom + 30, { steps: 3 });
		await page.mouse.up();
		await expect
			.poll(async () => (await boxOf(cells.first())).height)
			.toBeCloseTo(first.height + 30, 0);

		const { xml } = await savedDocument(page, 'dragged.docx');
		const grid = [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((match) => Number(match[1]));
		expect(Math.abs(grid[0]! - grid[1]! - 1800)).toBeLessThanOrEqual(60);
		expect(xml).toMatch(/<w:trHeight [^>]*w:hRule="atLeast"/);

		// One undo step each.
		await page.keyboard.press('Control+z');
		await page.keyboard.press('Control+z');
		await expect.poll(async () => (await boxOf(cells.first())).width).toBeCloseTo(first.width, 0);
	});

for (const view of ['Print Layout', 'Draft'])
	test(`${view}: a press on a border without a drag puts the caret in the cell`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1500, height: 960 });
		await page.goto('/?framework=vanilla');
		await newDocument(page);
		await insertTableOfSize(page, 2, 2);
		const editor = page.locator('docx-editor');
		const text = editor.locator('.ProseMirror td');
		await clickInEditor(text.first().locator('p'));
		await page.keyboard.type('Left');
		await clickInEditor(text.nth(1).locator('p'));
		await page.keyboard.type('Right');
		// A cell that is much higher than its text.
		await page.keyboard.press('Enter');
		await page.keyboard.press('Enter');
		await page.keyboard.press('Enter');
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('button', { name: view, exact: true }).click();
		const cells = view === 'Draft' ? text : editor.locator('.dve-print-pages .dve-print-cell');
		await expect(cells).toHaveCount(4);
		const canvas = editor.locator('.dve-canvas');
		const press = async (x: number, y: number) => {
			await expect(async () => {
				await page.mouse.move(x - 9, y);
				await page.mouse.move(x, y);
				await expect(canvas).toHaveAttribute('data-table-resize', /column|row/, { timeout: 500 });
			}).toPass();
			await page.mouse.down();
			await page.mouse.up();
		};
		const left = await boxOf(cells.first());
		const right = await boxOf(cells.nth(1));

		await press(right.x + 2, right.y + 10);
		await page.keyboard.type('1');
		await expect(text.nth(1)).toHaveText('1Right');
		await press(left.x + 1, left.y + left.height / 2);
		await page.keyboard.type('2');
		await expect(text.first()).toHaveText('2Left');
		await press(left.x + left.width - 2, left.y + 10);
		await page.keyboard.type('3');
		await expect(text.first()).toHaveText('2Left3');
		await press(right.x + right.width - 2, right.y + 10);
		await page.keyboard.type('4');
		await expect(text.nth(1)).toHaveText('1Right4');
		await press(left.x + 12, left.y + left.height - 2);
		await page.keyboard.press('End');
		await page.keyboard.type('5');
		await expect(text.first()).toHaveText('2Left35');
		// Nothing was resized.
		expect((await boxOf(cells.first())).width).toBeCloseTo(left.width, 0);
	});
