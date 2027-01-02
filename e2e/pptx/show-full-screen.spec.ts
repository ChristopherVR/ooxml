/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * A show in a page that fills the screen already, in every binding: the show fills it over the page,
 * and its end leaves the page as it was.
 *
 * Run: bunx playwright test show-full-screen
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { fixture, loadDeck } from './support/deck';

const full = (page: Page) =>
	page.evaluate(() => {
		const element = document.fullscreenElement;
		return element === document.documentElement ? 'page' : element ? 'show' : 'none';
	});

test('a show leaves the full screen of the page alone', async ({ page }) => {
	await loadDeck(page, fixture('format-painter.pptx'));
	await page.evaluate(() => document.documentElement.requestFullscreen());
	await expect.poll(() => full(page)).toBe('page');
	await page.getByRole('button', { name: 'From Beginning' }).first().click();
	await expect.poll(() => full(page)).toBe('show');
	// The show is running, and so is the listener that ends it.
	await page.waitForTimeout(500);
	await page.keyboard.press('Escape');
	await expect.poll(() => full(page)).toBe('page');
	await expect(page.getByRole('button', { name: 'From Beginning' }).first()).toBeVisible();
});
