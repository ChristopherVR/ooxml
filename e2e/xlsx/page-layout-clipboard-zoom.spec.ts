import { expect, test, type Page } from '@playwright/test';
import {
	editor,
	formulaBarValue,
	goToCell,
	newWorkbook,
	statusBar,
	typeInActiveCell,
} from './helpers';

const view = (page: Page, id: 'normal' | 'pageLayout' | 'pageBreak') =>
	statusBar(page).locator(`[data-id="${id}"]`);
const slider = (page: Page) => statusBar(page).getByRole('slider', { name: 'Zoom level' });
const pageCells = (page: Page) => editor(page).locator('.xpl-inner td');

const saveBytes = (page: Page) =>
	editor(page).evaluate(async (node) => [
		...new Uint8Array(
			await (await (node as unknown as { save(): Promise<Blob> }).save()).arrayBuffer(),
		),
	]);
const load = (page: Page, data: number[]) =>
	editor(page).evaluate(
		async (node, bytes) =>
			(node as unknown as { load(b: Uint8Array, name: string): Promise<void> }).load(
				new Uint8Array(bytes),
				'zooms.xlsx',
			),
		data,
	);

test('Page Layout view copies, cuts, pastes and undoes like Normal view', async ({ page }) => {
	await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
	await newWorkbook(page);
	await typeInActiveCell(page, 'Alpha');
	await goToCell(page, 'A2');
	await typeInActiveCell(page, 'Beta');
	await view(page, 'pageLayout').click();
	const root = editor(page).locator('.xpl-root');
	await expect(root).toBeVisible();
	await pageCells(page)
		.filter({ hasText: /^Alpha$/ })
		.click();
	await root.focus();
	await page.keyboard.press('Control+C');
	await expect(editor(page).locator('.xpl-ants')).toHaveCount(1);
	await page.keyboard.press('ArrowDown');
	await page.keyboard.press('ArrowDown');
	await page.keyboard.press('ArrowDown');
	await page.keyboard.press('Control+V');
	await expect(pageCells(page).filter({ hasText: /^Alpha$/ })).toHaveCount(2);
	await page.keyboard.press('Control+Z');
	await expect(pageCells(page).filter({ hasText: /^Alpha$/ })).toHaveCount(1);
	await page.keyboard.press('Control+Y');
	await expect(pageCells(page).filter({ hasText: /^Alpha$/ })).toHaveCount(2);

	// Escape ends the marquee; cut moves A1 to A6 (A1 is emptied, so two Alpha cells remain).
	await page.keyboard.press('Escape');
	await expect(editor(page).locator('.xpl-ants')).toHaveCount(0);
	for (let i = 0; i < 3; i++) await page.keyboard.press('ArrowUp');
	await page.keyboard.press('Control+X');
	await expect(editor(page).locator('.xpl-ants')).toHaveCount(1);
	for (let i = 0; i < 5; i++) await page.keyboard.press('ArrowDown');
	await page.keyboard.press('Control+V');
	await expect(editor(page).locator('.xpl-ants')).toHaveCount(0);
	await expect(pageCells(page).filter({ hasText: /^Alpha$/ })).toHaveCount(2);
	await expect(pageCells(page).filter({ hasText: /^Beta$/ })).toHaveCount(1);
});

test('each view keeps its own zoom, the slider edits the view shown and a save keeps them', async ({
	page,
}) => {
	await newWorkbook(page);
	await typeInActiveCell(page, 'Zoomed');
	await slider(page).fill('120');
	await expect(slider(page)).toHaveValue('120');

	await view(page, 'pageLayout').click();
	await expect(slider(page)).toHaveValue('100');
	await slider(page).fill('150');
	await expect(slider(page)).toHaveValue('150');

	await view(page, 'pageBreak').click();
	await expect(slider(page)).toHaveValue('60');
	await slider(page).fill('80');

	await view(page, 'normal').click();
	await expect(slider(page)).toHaveValue('120');
	await view(page, 'pageLayout').click();
	await expect(slider(page)).toHaveValue('150');

	// A save keeps the three zooms; reopening restores each when its view is shown.
	const bytes = await saveBytes(page);
	await load(page, bytes);
	await expect(view(page, 'pageLayout')).toHaveAttribute('aria-pressed', 'true');
	await expect(slider(page)).toHaveValue('150');
	await view(page, 'normal').click();
	await expect(slider(page)).toHaveValue('120');
	await view(page, 'pageBreak').click();
	await expect(slider(page)).toHaveValue('80');
});

test('Page Break Preview copies and pastes through the same clipboard', async ({ page }) => {
	await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
	await newWorkbook(page);
	await typeInActiveCell(page, 'Gamma');
	await view(page, 'pageBreak').click();
	await expect(editor(page).locator('.xgpb-layer')).toBeVisible();
	await goToCell(page, 'A1');
	await page.keyboard.press('Control+C');
	await goToCell(page, 'B3');
	await page.keyboard.press('Control+V');
	await expect.poll(() => formulaBarValue(page)).toBe('Gamma');
	await page.keyboard.press('Control+Z');
	await expect.poll(() => formulaBarValue(page)).toBe('');
});
