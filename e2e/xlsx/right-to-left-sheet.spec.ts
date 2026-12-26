import { expect, test, type Locator, type Page } from '@playwright/test';
import type { Workbook } from 'ooxml-core/xlsx';
import {
	clickRibbonControl,
	editor,
	formulaBarValue,
	FRAMEWORKS,
	goToCell,
	grid,
	nameBoxValue,
	newWorkbook,
	pageErrors,
	ribbon,
	typeInActiveCell,
} from './helpers';

interface SheetEditor extends HTMLElement {
	workbook: Workbook;
}

const rect = async (target: Locator) => {
	const box = (await target.boundingBox())!;
	return { ...box, right: box.x + box.width, bottom: box.y + box.height };
};
const heading = (page: Page, name: string) =>
	grid(page)
		.locator('.xg-hdr-col .xg-hd:visible')
		.filter({ hasText: new RegExp(`^${name}$`) });
const rowHeading = (page: Page, name: string) =>
	grid(page)
		.locator('.xg-hdr-row .xg-hd:visible')
		.filter({ hasText: new RegExp(`^${name}$`) });
const turned = (page: Page) =>
	editor(page).evaluate(
		(node) => (node as SheetEditor).workbook.sheets[0]!.view.rightToLeft as boolean,
	);

async function turn(page: Page) {
	await ribbon(page).getByRole('tab', { name: 'Page Layout', exact: true }).click();
	await clickRibbonControl(
		page,
		ribbon(page).locator('[data-command="page.sheet-right-to-left"]').first(),
	);
}

for (const framework of FRAMEWORKS)
	test(`${framework}: Sheet Right-to-Left turns the grid round, with undo`, async ({ page }) => {
		const errors = pageErrors(page);
		await newWorkbook(page, framework);
		await typeInActiveCell(page, 'First');
		await turn(page);
		await expect.poll(() => turned(page)).toBe(true);
		const [a, b, one] = await Promise.all([
			rect(heading(page, 'A')),
			rect(heading(page, 'B')),
			rect(rowHeading(page, '1')),
		]);
		expect(b.right).toBeCloseTo(a.x, 0);
		expect(one.x).toBeCloseTo(a.right, 0);
		// The arrows move as they point.
		await goToCell(page, 'B2');
		await page.keyboard.press('ArrowLeft');
		expect(await nameBoxValue(page)).toBe('C2');
		await page.keyboard.press('ArrowRight');
		await page.keyboard.press('ArrowRight');
		expect(await nameBoxValue(page)).toBe('A2');
		await page.keyboard.press('Control+Z');
		await expect.poll(() => turned(page)).toBe(false);
		const plain = await rect(heading(page, 'B'));
		expect(plain.x).toBeCloseTo((await rect(heading(page, 'A'))).right, 0);
		expect(errors).toEqual([]);
	});

test('the pointer, the scroll bar and the editor follow a right-to-left sheet', async ({
	page,
}) => {
	await newWorkbook(page);
	await typeInActiveCell(page, '1');
	await turn(page);
	await expect.poll(() => turned(page)).toBe(true);
	const view = await rect(grid(page));
	const a = await rect(heading(page, 'A'));
	const c = await rect(heading(page, 'C'));
	const one = await rect(rowHeading(page, '1'));
	const three = await rect(rowHeading(page, '3'));

	// The headings touch the right edge, the vertical scroll bar takes the left one.
	expect(view.right - one.right).toBeLessThan(2);
	const bar = await grid(page)
		.locator('.xg-scroller')
		.evaluate((node: HTMLElement) => ({
			width: node.offsetWidth - node.clientWidth,
			left: node.scrollLeft,
		}));
	const window = await rect(grid(page).locator('.xg-view'));
	expect(window.x - view.x).toBeCloseTo(bar.width, 0);
	expect(bar.left).toBe(0);

	// A drag from A1 to C3 selects what it passed over.
	const middle = (box: { x: number; width: number }) => box.x + box.width / 2;
	await page.mouse.move(middle(a), one.y + one.height / 2);
	await page.mouse.down();
	await page.mouse.move(middle(c), three.y + three.height / 2, { steps: 6 });
	await page.mouse.up();
	const outline = await rect(grid(page).locator('.xg-q-main .xg-outline'));
	expect(outline.x).toBeCloseTo(c.x, 0);
	expect(outline.bottom).toBeCloseTo(three.bottom, 0);

	// The fill handle is at the end of the columns: the bottom left corner.
	await goToCell(page, 'A1');
	const handle = grid(page).locator('.xg-q-main [data-handle="fill"]');
	await handle.hover();
	const grip = await rect(handle);
	expect(Math.abs(middle(grip) - a.x)).toBeLessThan(3);
	await page.mouse.down();
	await page.mouse.move(middle(c), one.y + one.height / 2, { steps: 6 });
	await page.mouse.up();
	await goToCell(page, 'C1');
	expect(await formulaBarValue(page)).toBe('1');

	// The border at the left of a heading makes its column wider to the left.
	await page.mouse.move(a.x, a.y + a.height / 2);
	await page.mouse.down();
	await page.mouse.move(a.x - 50, a.y + a.height / 2, { steps: 5 });
	await page.mouse.up();
	const wider = await rect(heading(page, 'A'));
	expect(wider.right).toBeCloseTo(a.right, 0);
	expect(wider.width).toBeCloseTo(a.width + 50, 0);

	// Editing starts over the cell; the text grows along the columns.
	await goToCell(page, 'B2');
	await grid(page).focus();
	await page.keyboard.type('a text that is much longer than the cell it is typed into');
	const box = await rect(grid(page).locator('.xg-editor-host'));
	const b = await rect(heading(page, 'B'));
	expect(Math.abs(box.right - b.right)).toBeLessThan(3);
	expect(box.width).toBeGreaterThan(b.width * 2);
	await page.keyboard.press('Escape');

	// A later column comes into view from the left.
	await goToCell(page, 'AZ1');
	const later = await rect(heading(page, 'AZ'));
	expect(later.x).toBeGreaterThanOrEqual(window.x - 1);
	expect(later.right).toBeLessThan(wider.x);
	expect(
		await grid(page)
			.locator('.xg-scroller')
			.evaluate((node) => node.scrollLeft),
	).toBeLessThan(0);
});

test('Print Preview and Page Layout view show a right-to-left sheet from the right', async ({
	page,
}) => {
	await newWorkbook(page);
	await typeInActiveCell(page, 'First');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, 'Second');
	await turn(page);
	await ribbon(page).locator('[data-command="page.preview"]').click();
	const frame = editor(page).locator('[data-dialog="print-preview"] iframe').contentFrame();
	await expect(frame.locator('td', { hasText: 'First' })).toBeVisible();
	const [first, second, content] = await Promise.all([
		rect(frame.locator('td', { hasText: 'First' })),
		rect(frame.locator('td', { hasText: 'Second' })),
		rect(frame.locator('.xve-print-content').first()),
	]);
	expect(first.right).toBeCloseTo(content.right, 0);
	expect(second.right).toBeCloseTo(first.x, 0);
	await page.keyboard.press('Escape');

	await ribbon(page).getByRole('tab', { name: 'View', exact: true }).click();
	await clickRibbonControl(page, ribbon(page).locator('[data-command="view.page-layout"]:visible'));
	const sheet = editor(page).locator('.xpl-page').first();
	const cell = await rect(sheet.locator('td', { hasText: 'First' }));
	const next = await rect(sheet.locator('td', { hasText: 'Second' }));
	expect(next.right).toBeCloseTo(cell.x, 0);
	const rows = await rect(sheet.locator('.xpl-rowhdr').first());
	expect(rows.x).toBeGreaterThanOrEqual(cell.right);
});

test('a right-to-left page does not turn the pages of a left-to-right sheet', async ({ page }) => {
	await newWorkbook(page);
	await typeInActiveCell(page, 'First!');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, 'Second');
	await page.evaluate(() => (document.documentElement.dir = 'rtl'));
	await ribbon(page).getByRole('tab', { name: 'View', exact: true }).click();
	await clickRibbonControl(page, ribbon(page).locator('[data-command="view.page-layout"]:visible'));
	const sheet = editor(page).locator('.xpl-page').first();
	const first = sheet.locator('td', { hasText: 'First!' });
	const [cell, next, label] = await Promise.all([
		rect(first),
		rect(sheet.locator('td', { hasText: 'Second' })),
		rect(sheet.locator('.xpl-colhdr').first()),
	]);
	expect(next.x).toBeCloseTo(cell.right, 0);
	// The headings are placed on their own: they have to name the columns under them.
	expect(Math.abs(cell.x - label.x)).toBeLessThanOrEqual(1);
	await expect(first).toHaveCSS('direction', 'ltr');
});
