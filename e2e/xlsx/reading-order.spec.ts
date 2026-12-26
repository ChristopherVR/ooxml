import { expect, test, type Locator, type Page } from '@playwright/test';
import {
	clickRibbonControl,
	editor,
	FRAMEWORKS,
	goToCell,
	grid,
	newWorkbook,
	pageErrors,
	ribbon,
	typeInActiveCell,
} from './helpers';

const HEBREW = '\u05e9\u05dc\u05d5\u05dd';
const ARABIC = '\u0645\u0631\u062d\u0628\u0627';

const rect = async (target: Locator) => {
	const box = (await target.boundingBox())!;
	return { ...box, right: box.x + box.width };
};
/** Distance from the text of a cell to both edges of its column. */
async function gaps(page: Page, column: string, text: string) {
	const heading = grid(page)
		.locator('.xg-hdr-col .xg-hd:visible')
		.filter({ hasText: new RegExp(`^${column}$`) });
	const [cell, shown] = await Promise.all([
		rect(heading),
		rect(grid(page).locator('.xg-tx', { hasText: text }).first()),
	]);
	return { left: shown.x - cell.x, right: cell.right - shown.right };
}

async function setDirection(page: Page, name: string) {
	await grid(page).focus();
	await page.keyboard.press('Control+1');
	const dialog = editor(page).locator('[data-dialog="format-cells"]');
	await dialog.getByRole('tab', { name: 'Alignment' }).click();
	await dialog.getByLabel('Text direction:').selectOption({ label: name });
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(dialog).toHaveCount(0);
}

for (const framework of FRAMEWORKS)
	test(`${framework}: text starts at the side it is read from`, async ({ page }) => {
		const errors = pageErrors(page);
		await newWorkbook(page, framework);
		for (const [cell, text] of [
			['A1', HEBREW],
			['A2', ARABIC],
			['A3', 'plain'],
		] as const) {
			await goToCell(page, cell);
			await typeInActiveCell(page, text);
		}
		for (const text of [HEBREW, ARABIC]) {
			const { left, right } = await gaps(page, 'A', text);
			expect(right).toBeLessThan(6);
			expect(left).toBeGreaterThan(right);
		}
		expect((await gaps(page, 'A', 'plain')).left).toBeLessThan(6);

		// As in Excel a set direction reorders the text and leaves it at its side.
		const direction = (text: string) =>
			expect(grid(page).locator('.xg-tx', { hasText: text }).first());
		await goToCell(page, 'A3');
		await setDirection(page, 'Right-to-Left');
		await direction('plain').toHaveCSS('direction', 'rtl');
		expect((await gaps(page, 'A', 'plain')).left).toBeLessThan(6);
		await page.keyboard.press('Control+Z');
		await direction('plain').toHaveCSS('direction', 'ltr');
		await goToCell(page, 'A1');
		await setDirection(page, 'Left-to-Right');
		await direction(HEBREW).toHaveCSS('direction', 'ltr');
		expect((await gaps(page, 'A', HEBREW)).right).toBeLessThan(6);
		expect(errors).toEqual([]);
	});

test('the cell editor and the preview follow the text', async ({ page }) => {
	await newWorkbook(page);
	await goToCell(page, 'C2');
	await grid(page).focus();
	await page.keyboard.type(`${HEBREW} ${HEBREW} ${HEBREW} ${HEBREW} ${HEBREW} ${HEBREW}`);
	const host = grid(page).locator('.xg-editor-host');
	await expect(host.locator('[dir="rtl"]')).toHaveCount(1);
	const column = await rect(
		grid(page).locator('.xg-hdr-col .xg-hd:visible').filter({ hasText: /^C$/ }),
	);
	const box = await rect(host);
	expect(Math.abs(box.right - column.right)).toBeLessThan(3);
	expect(box.width).toBeGreaterThan(column.width);
	await page.keyboard.press('Enter');
	// Long text runs over the empty cells at its left.
	expect((await gaps(page, 'C', HEBREW)).left).toBeLessThan(0);

	await goToCell(page, 'C4');
	await typeInActiveCell(page, 'plain');
	await ribbon(page).getByRole('tab', { name: 'Page Layout', exact: true }).click();
	await clickRibbonControl(page, ribbon(page).locator('[data-command="page.preview"]').first());
	const frame = editor(page).locator('[data-dialog="print-preview"] iframe').contentFrame();
	await expect(frame.getByText('plain')).toBeVisible();
	await expect(frame.locator('td', { hasText: HEBREW }).first()).toHaveCSS('direction', 'rtl');
	await expect(frame.locator('td', { hasText: 'plain' })).toHaveCSS('direction', 'ltr');
});
