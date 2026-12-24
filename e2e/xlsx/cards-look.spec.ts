/**
 * The opt-in cards look (`data-office-look="cards"` on the page root) in the Excel editor: the
 * ribbon, formula bar, grid with its sheet tabs and panes float 12px apart, a click still lands on
 * the cell under it, and switching the look off gives back the default chrome.
 */
import { expect, test } from '@playwright/test';
import { chromeStyles, setLook, style } from '../docx/cards-look';
import { editor, formulaBarValue, goToCell, nameBoxValue, newWorkbook, ribbon } from './helpers';

test.use({ viewport: { width: 1440, height: 900 } });
const CHROME = [
	'.xve-frame',
	'.xve-ribbon',
	'.xve-formula-row',
	'.xve-canvas-row',
	'.xve-grid-host',
	'.xve-tabs-row',
	'.xve-status',
	'.xve-comments-pane',
];

for (const theme of ['light', 'dark'] as const)
	test(`the cards look floats the Excel chrome and comes off clean (${theme})`, async ({
		page,
	}) => {
		await newWorkbook(page);
		await setLook(page, theme, null);
		await ribbon(page).getByRole('button', { name: 'Comments', exact: true }).click();
		const pane = editor(page).locator('.xve-comments-pane');
		await expect(pane).toBeVisible();
		const before = await chromeStyles(editor(page), CHROME);

		await setLook(page, theme, 'cards');
		const host = editor(page).locator('.xve-grid-host');
		const formula = editor(page).locator('.xve-formula-row');
		expect(await style(host, 'border-top-left-radius')).toBe('14px');
		expect(await style(formula, 'border-top-left-radius')).toBe('12px');
		expect(await style(pane, 'border-top-left-radius')).toBe('14px');
		const sheet = (await host.boundingBox())!;
		const bar = (await formula.boundingBox())!;
		const comments = (await pane.boundingBox())!;
		const tabs = (await editor(page).locator('.xve-tabs-row').boundingBox())!;
		expect(Math.round(sheet.y - bar.y - bar.height)).toBe(12);
		expect(Math.round(comments.x - sheet.x - sheet.width)).toBe(12);
		// The sheet tabs belong to the grid's card.
		expect(Math.round(tabs.y - sheet.y - sheet.height)).toBe(0);
		expect(Math.round(tabs.x - sheet.x)).toBe(0);
		await page.screenshot({ path: test.info().outputPath(`excel-${theme}.png`) });

		await setLook(page, theme, null);
		expect(await chromeStyles(editor(page), CHROME)).toEqual(before);
	});

test('a click and a drag select the cells under the pointer in the cards look', async ({
	page,
}) => {
	await newWorkbook(page);
	await setLook(page, 'light', 'cards');
	const cell = async (ref: string) => {
		await goToCell(page, ref);
		return (await editor(page).locator('.xg-outline').first().boundingBox())!;
	};
	const centre = (box: { x: number; y: number; width: number; height: number }) =>
		[box.x + box.width / 2, box.y + box.height / 2] as const;
	const target = await cell('C5');
	const far = await cell('E8');
	await cell('A1');
	await page.mouse.move(...centre(target));
	await page.mouse.down();
	await expect.poll(() => nameBoxValue(page)).toBe('C5');
	await page.mouse.move(...centre(far), { steps: 4 });
	await page.mouse.up();
	// Ctrl+Enter fills the selection: both corners of the drag were hit.
	await page.keyboard.type('7');
	await page.keyboard.press('Control+Enter');
	for (const [ref, value] of [
		['C5', '7'],
		['E8', '7'],
		['F8', ''],
	] as const) {
		await cell(ref);
		await expect.poll(() => formulaBarValue(page)).toBe(value);
	}
});

test('a narrow window and forced colours', async ({ page }) => {
	await newWorkbook(page);
	await setLook(page, 'light', 'cards');
	const host = editor(page).locator('.xve-grid-host');
	await page.emulateMedia({ forcedColors: 'active' });
	expect(await style(host, 'outline-style')).toBe('solid');
	await page.emulateMedia({ forcedColors: 'none' });
	await page.setViewportSize({ width: 760, height: 900 });
	expect(await style(host, 'border-top-left-radius')).toBe('0px');
	expect(await style(host, 'box-shadow')).toBe('none');
});
