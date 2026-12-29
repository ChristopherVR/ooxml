/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * A slide show with ink, in every binding: it runs where the browser refuses full screen, and the
 * question about the ink at its end takes the focus and keeps it.
 *
 * Run: bunx playwright test show-ink-question
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { fixture, loadDeck } from './support/deck';

/** Whether the focused element, shadow roots included, is inside a modal. */
const isFocusInModal = (page: Page) =>
	page.evaluate(() => {
		let node: Element | null = document.activeElement;
		while (node?.shadowRoot?.activeElement) {
			node = node.shadowRoot.activeElement;
		}
		while (node) {
			if (node.getAttribute('aria-modal') === 'true') {
				return true;
			}
			node = node.parentElement ?? ((node.getRootNode() as ShadowRoot).host || null);
		}
		return false;
	});

for (const isRefused of [false, true]) {
	const where = isRefused ? 'where full screen is refused' : 'in full screen';
	test(`a show ${where} asks about its ink and keeps the focus there`, async ({ page }) => {
		if (isRefused) {
			await page.addInitScript(() => {
				Element.prototype.requestFullscreen = () => Promise.reject(new TypeError('refused'));
			});
		}
		await loadDeck(page, fixture('format-painter.pptx'));
		await page.getByRole('button', { name: 'From Beginning' }).first().click();
		// The pen only answers in a running show.
		await page.waitForTimeout(500);
		await page.keyboard.press('Control+p');
		await page.mouse.move(500, 400);
		await page.mouse.down();
		await page.mouse.move(600, 440, { steps: 5 });
		await page.mouse.move(700, 420, { steps: 5 });
		await page.mouse.up();
		await page.keyboard.press('Escape');
		const discard = page.getByRole('button', { name: /^Discard/u });
		if (!(await discard.isVisible())) {
			// The first Escape may only put the pen down.
			await page.waitForTimeout(500);
			if (!(await discard.isVisible())) {
				await page.keyboard.press('Escape');
			}
		}
		await expect(discard).toBeVisible();
		await expect.poll(() => isFocusInModal(page)).toBe(true);
		for (const key of ['Tab', 'Tab', 'Tab', 'Shift+Tab', 'Shift+Tab', 'Shift+Tab']) {
			await page.keyboard.press(key);
			expect(await isFocusInModal(page), key).toBe(true);
		}
		await discard.click();
		await expect(discard).toBeHidden();
	});
}
