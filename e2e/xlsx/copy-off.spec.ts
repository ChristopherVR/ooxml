import { expect, test, type Page } from '@playwright/test';
import {
	editor,
	formulaBar,
	formulaBarValue,
	goToCell,
	grid,
	newWorkbook,
	statusBar,
	typeInActiveCell,
} from './helpers';

/** Sets `customization.capabilities.copy`, the object every binding forwards as one prop. */
const setCopy = (page: Page, copy: boolean) =>
	editor(page).evaluate((node, allowed) => {
		(node as unknown as { customization: unknown }).customization = allowed
			? null
			: { capabilities: { copy: false } };
	}, copy);
const writeClipboard = (page: Page, text: string) =>
	page.evaluate((value) => navigator.clipboard.writeText(value), text);
const readClipboard = (page: Page) => page.evaluate(() => navigator.clipboard.readText());

test.describe('customization.capabilities.copy: false', () => {
	test('Ctrl+C and Ctrl+X in the grid and the formula bar put nothing on the clipboard', async ({
		page,
	}) => {
		await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
		await newWorkbook(page);
		await goToCell(page, 'A1');
		await typeInActiveCell(page, 'secret');
		await setCopy(page, false);

		await writeClipboard(page, 'sentinel');
		await goToCell(page, 'A1');
		await grid(page).focus();
		await page.keyboard.press('Control+C');
		await page.keyboard.press('Control+X');
		expect(await readClipboard(page)).toBe('sentinel');
		// Copy and Cut do nothing, not even an internal copy: with an empty system clipboard a
		// paste would otherwise take the workbook's own payload.
		await writeClipboard(page, '');
		await goToCell(page, 'A1');
		await grid(page).focus();
		await page.keyboard.press('Control+C');
		await goToCell(page, 'B1');
		await grid(page).focus();
		await page.keyboard.press('Control+V');
		await expect.poll(() => formulaBarValue(page)).toBe('');

		// The formula bar shows the cell's text and would copy it natively.
		await writeClipboard(page, 'sentinel');
		await goToCell(page, 'A1');
		const bar = formulaBar(page).locator('textarea');
		await bar.click();
		await page.keyboard.press('Control+A');
		await page.keyboard.press('Control+C');
		expect(await readClipboard(page)).toBe('sentinel');
		// A refused cut leaves the field's text in place.
		await page.keyboard.press('Control+X');
		await expect(bar).toHaveValue('secret');
		expect(await readClipboard(page)).toBe('sentinel');
		await page.keyboard.press('Escape');

		// Control: with copy on again, the grid and the formula bar reach the system clipboard.
		await setCopy(page, true);
		await goToCell(page, 'A1');
		await grid(page).focus();
		await page.keyboard.press('Control+C');
		await expect.poll(() => readClipboard(page)).toContain('secret');
		await page.keyboard.press('Escape');
		await writeClipboard(page, 'sentinel');
		await bar.click();
		await page.keyboard.press('Control+A');
		await page.keyboard.press('Control+C');
		await expect.poll(() => readClipboard(page)).toBe('secret');
		await page.keyboard.press('Escape');
	});
	test('Ctrl+C and Ctrl+X in Page Layout view copy nothing and show no marquee', async ({
		page,
	}) => {
		await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
		await newWorkbook(page);
		await typeInActiveCell(page, 'Alpha');
		await setCopy(page, false);
		await writeClipboard(page, 'sentinel');
		await statusBar(page).locator('[data-id="pageLayout"]').click();
		const root = editor(page).locator('.xpl-root');
		await expect(root).toBeVisible();
		await editor(page)
			.locator('.xpl-inner td')
			.filter({ hasText: /^Alpha$/ })
			.click();
		await root.focus();
		await page.keyboard.press('Control+C');
		await page.keyboard.press('Control+X');
		await expect(editor(page).locator('.xpl-ants')).toHaveCount(0);
		expect(await readClipboard(page)).toBe('sentinel');

		// Control: with copy on, the same keys copy and show the marquee.
		await setCopy(page, true);
		await root.focus();
		await page.keyboard.press('Control+C');
		await expect(editor(page).locator('.xpl-ants')).toHaveCount(1);
		await expect.poll(() => readClipboard(page)).toContain('Alpha');
	});
});
