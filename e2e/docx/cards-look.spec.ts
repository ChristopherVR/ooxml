/**
 * The opt-in cards look (`data-office-look="cards"` on the page root) in the Word editor: the
 * ribbon, page area and panes float 12px apart, the ruler and the page keep lining up, and
 * switching the look off gives back every computed style of the default chrome.
 */
import { expect, test, type Page } from '@playwright/test';
import { chromeStyles, setLook, style } from '../cards-look';
import { openSample } from './helpers';

test.use({ viewport: { width: 1440, height: 900 } });
const CHROME = [
	'.dve-frame',
	'.dve-ribbon',
	'.dve-body',
	'.dve-canvas',
	'.dve-status',
	'office-ui-title-bar',
	'office-ui-status-bar',
	'office-ui-comments-pane',
];

const word = (page: Page) => page.locator('docx-editor');

for (const theme of ['light', 'dark'] as const)
	test(`the cards look floats the Word chrome and comes off clean (${theme})`, async ({ page }) => {
		await openSample(page);
		await setLook(page, theme, null);
		await word(page).getByRole('button', { name: 'Comments', exact: true }).first().click();
		await expect(word(page).locator('office-ui-comments-pane')).toBeVisible();
		const before = await chromeStyles(word(page), CHROME);

		await setLook(page, theme, 'cards');
		const canvas = word(page).locator('.dve-canvas');
		const pane = word(page).locator('office-ui-comments-pane');
		const ribbon = word(page).locator('.dve-ribbon');
		expect(await style(canvas, 'border-top-left-radius')).toBe('14px');
		expect(await style(pane, 'border-top-left-radius')).toBe('14px');
		expect(await style(ribbon, 'border-top-left-radius')).toBe('12px');
		expect(await style(canvas, 'box-shadow')).not.toBe('none');
		const [area, comments] = [(await canvas.boundingBox())!, (await pane.boundingBox())!];
		expect(Math.round(comments.x - area.x - area.width)).toBe(12);
		await page.screenshot({ path: test.info().outputPath(`word-${theme}.png`) });

		await setLook(page, theme, null);
		expect(await chromeStyles(word(page), CHROME)).toEqual(before);
	});

test('clicks, typing and the ruler follow the page under the cards look', async ({ page }) => {
	await openSample(page);
	await setLook(page, 'light', 'cards');
	const title = word(page).locator('.ProseMirror').getByText('Document title').first();
	const box = (await title.boundingBox())!;
	await page.mouse.click(box.x + 2, box.y + box.height / 2);
	await page.keyboard.type('Zz');
	await expect(word(page).locator('.ProseMirror')).toContainText('ZzDocument title');

	await word(page).getByRole('tab', { name: 'View', exact: true }).click();
	const ruler = word(page).getByRole('button', { name: 'Ruler', exact: true });
	if ((await ruler.getAttribute('aria-pressed')) !== 'true') await ruler.click();
	const offset = async () => {
		const scale = (await word(page).locator('.dve-ruler').first().boundingBox())!;
		const paper = (await word(page).locator('.dve-paper').first().boundingBox())!;
		return Math.abs(scale.x - paper.x);
	};
	await expect.poll(offset).toBeLessThanOrEqual(1);

	// The page area scrolls inside its card, not the frame around it.
	const canvas = word(page).locator('.dve-canvas');
	await canvas.hover();
	await page.mouse.wheel(0, 200);
	await expect.poll(() => canvas.evaluate((el) => el.scrollTop)).toBeGreaterThan(0);
	expect(
		await word(page)
			.locator('.dve-frame')
			.evaluate((el) => el.scrollTop),
	).toBe(0);
});

test('a narrow window and forced colours', async ({ page }) => {
	await openSample(page);
	await setLook(page, 'light', 'cards');
	const canvas = word(page).locator('.dve-canvas');
	await page.emulateMedia({ forcedColors: 'active' });
	expect(await style(canvas, 'outline-style')).toBe('solid');
	await page.emulateMedia({ forcedColors: 'none' });
	await page.setViewportSize({ width: 760, height: 900 });
	expect(await style(canvas, 'border-top-left-radius')).toBe('0px');
	expect(await style(canvas, 'box-shadow')).toBe('none');
});
