/**
 * The opt-in cards look (`data-office-look="cards"` on the page root) in the Visio editor: the
 * ribbon, Shapes window, drawing, page tabs and panes float 12px apart, a click still selects the
 * shape under it, and switching the look off gives back the default chrome.
 */
import { expect, test } from '@playwright/test';
import { chromeStyles, setLook, style } from '../docx/cards-look';
import { openDemo } from './demo-page';
import { taskPane } from './ribbon';

test.use({ viewport: { width: 1440, height: 900 } });
const CHROME = [
	'.toolbar',
	'.workspace',
	'.shapes-pane',
	'.canvas-area',
	'.viewport',
	'.inspector-pane',
	'.page-bar',
	'office-ui-status-bar',
];

for (const theme of ['light', 'dark'] as const)
	test(`the cards look floats the Visio chrome and comes off clean (${theme})`, async ({
		page,
	}) => {
		await openDemo(page);
		const viewer = page.locator('visio-viewer');
		await expect(viewer.locator('svg.paper')).toHaveCount(1);
		await setLook(page, theme, null);
		await taskPane(viewer, 'Shape Data');
		const pane = viewer.locator('.inspector-pane');
		await expect(pane).toBeVisible();
		const before = await chromeStyles(viewer, CHROME);

		await setLook(page, theme, 'cards');
		const shapes = viewer.locator('.shapes-pane');
		const canvas = viewer.locator('.canvas-area');
		for (const card of [shapes, canvas, pane])
			expect(await style(card, 'border-top-left-radius')).toBe('14px');
		expect(await style(viewer.locator('.page-bar'), 'border-top-left-radius')).toBe('12px');
		const [left, middle, right] = [
			(await shapes.boundingBox())!,
			(await canvas.boundingBox())!,
			(await pane.boundingBox())!,
		];
		expect(Math.round(middle.x - left.x - left.width)).toBe(12);
		expect(Math.round(right.x - middle.x - middle.width)).toBe(12);
		await page.screenshot({ path: test.info().outputPath(`visio-${theme}.png`) });

		await setLook(page, theme, null);
		expect(await chromeStyles(viewer, CHROME)).toEqual(before);
	});

test('a click selects the shape under it and Fit to Window centres the page', async ({ page }) => {
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await expect(viewer.locator('svg.paper')).toHaveCount(1);
	await setLook(page, 'light', 'cards');
	const shape = viewer.locator('svg.paper [data-shape-id="1"]').first();
	const box = (await shape.boundingBox())!;
	await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
	await expect(viewer.locator('[data-width-status]')).toHaveAttribute('value', /Width: /u);
	await viewer.getByRole('tab', { name: 'View', exact: true }).click();
	await viewer.getByRole('button', { name: 'Fit to Window', exact: true }).click();
	const area = (await viewer.locator('.viewport').boundingBox())!;
	const drawing = (await viewer.locator('svg.paper').boundingBox())!;
	expect(drawing.x).toBeGreaterThanOrEqual(area.x);
	expect(drawing.x + drawing.width).toBeLessThanOrEqual(area.x + area.width);
	expect(Math.abs(drawing.x + drawing.width / 2 - area.x - area.width / 2)).toBeLessThanOrEqual(1);
});

test('a narrow window and forced colours', async ({ page }) => {
	await openDemo(page);
	await setLook(page, 'light', 'cards');
	const canvas = page.locator('visio-viewer .canvas-area');
	await page.emulateMedia({ forcedColors: 'active' });
	expect(await style(canvas, 'outline-style')).toBe('solid');
	await page.emulateMedia({ forcedColors: 'none' });
	await page.setViewportSize({ width: 760, height: 900 });
	expect(await style(canvas, 'border-top-left-radius')).toBe('0px');
	expect(await style(canvas, 'box-shadow')).toBe('none');
});
