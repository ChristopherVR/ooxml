/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Design > Designer: ideas for the slide on screen in a pane of their own, made on the device, and
 * a pick that is one undo step. The same in every binding.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import {
	fixture,
	inspector,
	loadDeckAt,
	openRibbonTab,
	slideElements,
	thumbnail,
} from './support/deck';

const DECK = fixture('designer.pptx');

const command = (page: Page) =>
	page.locator('[data-ribbon-control="design.designer.designIdeas"]').first();
const pane = (page: Page) => page.locator('pptx-ui-designer-pane');
const ideas = (page: Page) => pane(page).getByRole('option');
const applied = (page: Page) => pane(page).getByRole('option', { selected: true });

async function open(page: Page, customization?: object): Promise<void> {
	const query = customization
		? `?customization=${encodeURIComponent(JSON.stringify(customization))}`
		: '';
	await loadDeckAt(page, `/${query}`, DECK);
	await openRibbonTab(page, 'Design');
}

async function openPane(page: Page, slide: number): Promise<void> {
	await thumbnail(page, slide).click();
	await command(page).click();
	await expect(ideas(page).first()).toBeVisible();
}

test.describe('Designer', () => {
	test('offers ideas, applies one as one undo step and replaces it by the next', async ({
		page,
	}) => {
		const requests: string[] = [];
		await open(page);
		await openPane(page, 1);
		page.on('request', (request) => requests.push(request.url()));
		const before = await slideElements(page).count();
		await expect(ideas(page).nth(1).locator('img')).toBeVisible();
		await ideas(page).nth(0).click();
		await expect(applied(page)).toHaveCount(1);
		await expect.poll(() => slideElements(page).count()).toBeGreaterThan(before);
		await ideas(page).nth(1).click();
		await expect(ideas(page).nth(1)).toHaveAttribute('aria-selected', 'true');
		await expect(applied(page)).toHaveCount(1);
		await page.keyboard.press('Control+z');
		await expect(ideas(page).nth(0)).toHaveAttribute('aria-selected', 'true');
		await page.keyboard.press('Control+z');
		await expect(applied(page)).toHaveCount(0);
		await expect(slideElements(page)).toHaveCount(before);
		// Only previews of the page itself: nothing is asked of any service.
		const { origin } = new URL(page.url());
		expect(requests.filter((url) => !/^(?:blob|data):/u.test(url))).toEqual(
			requests.filter((url) => url.startsWith(origin)),
		);
	});

	test('follows the slide and says why one gets no ideas', async ({ page }) => {
		await open(page);
		await openPane(page, 2);
		await expect(
			ideas(page)
				.filter({ has: page.locator('img') })
				.first(),
		).toBeVisible();
		await thumbnail(page, 3).click();
		await expect(
			pane(page)
				.getByRole('option', { name: /picture/iu })
				.first(),
		).toBeVisible();
		await thumbnail(page, 4).click();
		// The pane also announces it, in an element of its own.
		await expect(pane(page).locator('.status')).toContainText('drawn shapes');
		await expect(ideas(page)).toHaveCount(0);
	});

	test('works from the keyboard', async ({ page }) => {
		await open(page);
		await thumbnail(page, 1).click();
		await command(page).focus();
		await page.keyboard.press('Enter');
		await expect(ideas(page).first()).toBeVisible();
		await expect(pane(page).getByRole('heading')).toBeFocused();
		await page.keyboard.press('Tab');
		await page.keyboard.press('Tab');
		await expect(ideas(page).first()).toBeFocused();
		await page.keyboard.press('ArrowDown');
		await expect(ideas(page).nth(1)).toBeFocused();
		await page.keyboard.press('End');
		await expect(ideas(page).last()).toBeFocused();
		await page.keyboard.press('Home');
		await page.keyboard.press('Enter');
		await expect(ideas(page).first()).toHaveAttribute('aria-selected', 'true');
		await expect(ideas(page).first()).toBeFocused();
		await page.keyboard.press('Escape');
		await expect(page.locator('[data-pptx-viewport]').first()).toBeFocused();
		await expect(pane(page)).toBeVisible();
	});

	test('closes from the pane and the ribbon', async ({ page }) => {
		await open(page);
		await openPane(page, 1);
		await expect(command(page)).toHaveAttribute('expanded', 'true');
		await pane(page).getByRole('button', { name: 'Close' }).click();
		await expect(pane(page)).toHaveCount(0);
		await expect(command(page)).toHaveAttribute('expanded', 'false');
		await command(page).click();
		await expect(pane(page)).toBeVisible();
		await command(page).click();
		await expect(pane(page)).toHaveCount(0);
	});

	test('gives way to the Format pane and brings it back', async ({ page }) => {
		const toggle = page.getByRole('button', { name: 'Toggle inspector panel' }).first();
		await open(page);
		await expect(inspector(page)).toBeVisible();
		await openPane(page, 1);
		await expect(inspector(page)).toBeHidden();
		await pane(page).getByRole('button', { name: 'Close' }).click();
		await expect(inspector(page)).toBeVisible();
		await command(page).click();
		await expect(ideas(page).first()).toBeVisible();
		await toggle.click();
		await expect(pane(page)).toHaveCount(0);
		await expect(inspector(page)).toBeVisible();
	});

	for (const other of [
		{ name: 'Comments', tab: 'Review', control: 'review.comments.showComments' },
		{ name: 'Selection', tab: 'View', control: 'view.show.selectionPane' },
	]) {
		test(`gives way to the ${other.name} pane and brings it back`, async ({ page }) => {
			const otherPane = page
				.locator('[data-pptx-comments-panel], [data-pptx-selection-pane]')
				.first();
			const press = async (tab: string, control: string) => {
				await openRibbonTab(page, tab);
				await page.locator(`[data-ribbon-control="${control}"]`).first().click();
			};
			await open(page);
			await press(other.tab, other.control);
			await expect(otherPane).toBeVisible();
			await press('Design', 'design.designer.designIdeas');
			await expect(ideas(page).first()).toBeVisible();
			await expect(otherPane).toBeHidden();
			await pane(page).getByRole('button', { name: 'Close' }).click();
			await expect(otherPane).toBeVisible();
			// Its command opens it over Designer, and does not close it unseen.
			await press('Design', 'design.designer.designIdeas');
			await expect(ideas(page).first()).toBeVisible();
			await press(other.tab, other.control);
			await expect(pane(page)).toHaveCount(0);
			await expect(otherPane).toBeVisible();
		});
	}

	test('is gone when the host turns it off', async ({ page }) => {
		await open(page, { designer: { enabled: false } });
		await expect(command(page)).toBeHidden();
	});
});
