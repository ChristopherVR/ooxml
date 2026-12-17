/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * Two slide-show fixes that every binding maps from one shared descriptor, checked where a unit
 * test cannot see them: on the painted page.
 *
 *  - The laser pointer is a fixed 16 px round dot (`laserPointerDotStyle`, issue #1137). It used to
 *    be a circle inside a stretched SVG, which covered a fifth of the slide as an oval on 16:9.
 *  - The audience window only mirrors the presenter (`slideShowChrome`, issue #1138): it mounts no
 *    show toolbar, and a click on its last slide neither opens an end screen nor leaves the show.
 *
 * Run: PPTX_E2E_PORT_OFFSET=600 bunx playwright test slide-show-audience-laser --project=react
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { loadDeck, SAMPLE_DECK } from './support/deck';
import { nextPaint } from './support/render-ready';
import {
	goToSlide,
	SHOW_STAGE,
	shownSlideNumber,
	startPresenting,
	waitForShowSettled,
} from './support/show';

test.use({ viewport: { width: 1440, height: 900 } });
test.setTimeout(120_000);

/** The sample deck's last slide (it has seven, at 16:9). */
const LAST_SLIDE = 7;

/** The largest painted slide of the running show. */
async function showStageBox(page: Page): Promise<{ x: number; y: number; w: number; h: number }> {
	return page.evaluate((selector) => {
		const boxes = [...document.querySelectorAll(selector)]
			.map((node) => node.getBoundingClientRect())
			.filter((box) => box.width > 0 && box.height > 0)
			.sort((a, b) => b.width * b.height - a.width * a.height);
		const box = boxes[0];
		return box
			? { x: box.left, y: box.top, w: box.width, h: box.height }
			: { x: 0, y: 0, w: 0, h: 0 };
	}, SHOW_STAGE);
}

/** Open Presenter View from a running show's toolbar. */
async function openPresenterView(page: Page): Promise<void> {
	const view = page.viewportSize() ?? { width: 1440, height: 900 };
	await page.mouse.move(view.width / 2, view.height - 40);
	await page.mouse.move(view.width / 2 + 1, view.height - 42);
	const control = page.locator('[data-pptx-present-control="presenter-view"]').first();
	await control.waitFor();
	await waitForShowSettled(page);
	await control.click({ force: true });
	await page.locator('[data-pptx-presenter-control]').first().waitFor();
	await nextPaint(page);
}

test('the laser pointer is a small round dot on a 16:9 slide', async ({ page }) => {
	await loadDeck(page, SAMPLE_DECK);
	await startPresenting(page);
	const stage = await showStageBox(page);
	expect(stage.w / stage.h).toBeCloseTo(16 / 9, 1);

	await page.keyboard.press('Control+l');
	const laser = page.locator('[data-pptx-laser]').first();
	await expect(async () => {
		await page.mouse.move(stage.x + stage.w / 2, stage.y + stage.h / 2);
		await page.mouse.move(stage.x + stage.w / 2 + 4, stage.y + stage.h / 2 + 3);
		await expect(laser).toBeVisible({ timeout: 1_000 });
	}).toPass({ timeout: 15_000 });

	const dot = (await laser.boundingBox()) ?? { x: 0, y: 0, width: 0, height: 0 };
	// A fixed 16 px dot (a few px of tolerance for sub-pixel rounding), round, and a tiny part of
	// the slide rather than the fifth it used to cover.
	expect(dot.width).toBeGreaterThanOrEqual(12);
	expect(dot.width).toBeLessThanOrEqual(20);
	expect(Math.abs(dot.width - dot.height)).toBeLessThan(1);
	expect(dot.width).toBeLessThan(stage.w / 20);
	// Centred on the pointer.
	expect(Math.abs(dot.x + dot.width / 2 - (stage.x + stage.w / 2 + 4))).toBeLessThan(4);
	expect(Math.abs(dot.y + dot.height / 2 - (stage.y + stage.h / 2 + 3))).toBeLessThan(4);
	await expect(laser).toHaveCSS('border-radius', '50%');
});

test('the audience window has no show toolbar and a click on its last slide does not end the show', async ({
	page,
}) => {
	await loadDeck(page, SAMPLE_DECK);
	await goToSlide(page, LAST_SLIDE);
	await startPresenting(page);
	await expect.poll(() => shownSlideNumber(page)).toBe(LAST_SLIDE);
	await openPresenterView(page);

	const popup = page.waitForEvent('popup');
	await page.locator('[data-pptx-presenter-control="audience"]').first().click({ force: true });
	const audience = await popup;
	await audience.waitForURL(/#pptx-audience/u, { timeout: 30_000 });
	await audience.locator(SHOW_STAGE).first().waitFor({ timeout: 60_000 });
	await expect.poll(() => shownSlideNumber(audience), { timeout: 30_000 }).toBe(LAST_SLIDE);

	// A mirror: marked for host styling, with none of the presenter's controls.
	await expect(audience.locator('[data-pptx-audience]').first()).toBeAttached();
	await expect(audience.locator('pptx-ui-present-toolbar')).toHaveCount(0);
	await expect(audience.locator('[data-pptx-present-control]')).toHaveCount(0);

	// Clicks and keys on the last slide used to open the end screen, whose next click left the
	// show. The audience only follows the presenter now.
	const stage = await showStageBox(audience);
	for (let click = 0; click < 2; click += 1) {
		await audience.mouse.click(stage.x + stage.w / 2, stage.y + stage.h / 2);
		await nextPaint(audience);
	}
	await audience.keyboard.press('ArrowRight');
	await nextPaint(audience);
	await expect(audience.locator('[data-pptx-end-of-show]')).toHaveCount(0);
	await expect(audience.locator(SHOW_STAGE).first()).toBeAttached();
	expect(await shownSlideNumber(audience)).toBe(LAST_SLIDE);
	await expect(audience.locator('[data-pptx-audience]').first()).toBeAttached();
	// The presenter is still presenting.
	await expect(page.locator('[data-pptx-presenter-control]').first()).toBeAttached();
	await audience.close();
});
