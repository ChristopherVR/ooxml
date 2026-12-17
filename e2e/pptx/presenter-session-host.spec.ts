/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * Issue #897: a viewer in an opaque-origin sandboxed frame has no IndexedDB and no
 * BroadcastChannel, so Open Audience Window used to close the popup without a word. With the
 * `presenterSession` option the host carries the hand-off itself.
 *
 * Each demo opened with `?hostAudience=1` passes a `presenterSession` that hands the deck and the
 * slide-show snapshots to the audience window over `postMessage`
 * (`demos/pptx/shared/demo-presenter-session.ts`). This spec takes the browser's hand-off
 * channels away, as an opaque origin does, and checks that the audience window still receives the
 * deck and follows the presenter, in every binding.
 *
 * Run: bunx playwright test presenter-session-host
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { loadDeck, SAMPLE_DECK } from './support/deck';
import { nextPaint } from './support/render-ready';
import { SHOW_STAGE, waitForShowSettled } from './support/show';
import { presentingStageText } from './support/slide-text';

test.use({ viewport: { width: 1440, height: 900 } });
test.setTimeout(120_000);

async function openPresenterView(page: Page): Promise<void> {
	await page
		.getByRole('button', { name: /^present$|slide show/iu })
		.first()
		.click({ force: true });
	await waitForShowSettled(page);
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

test('the host hands the audience window its deck and slides without IndexedDB or BroadcastChannel', async ({
	page,
	context,
}) => {
	await context.addInitScript(() => {
		// What an opaque origin lacks: no BroadcastChannel partner, no IndexedDB for the deck.
		Reflect.deleteProperty(window, 'BroadcastChannel');
		const factory = window.indexedDB;
		const open = factory.open.bind(factory);
		factory.open = (name: string, version?: number) => {
			if (name === 'pptx-viewer-presentation') {
				throw new DOMException('The frame has an opaque origin.', 'SecurityError');
			}
			return open(name, version);
		};
	});
	await loadDeck(page, SAMPLE_DECK, '/?hostAudience=1');
	await openPresenterView(page);

	const popup = page.waitForEvent('popup');
	await page.locator('[data-pptx-presenter-control="audience"]').first().click({ force: true });
	const audience = await popup;
	await audience.waitForURL(/[?&]hostAudience=1.*#pptx-audience&nonce=/u, { timeout: 30_000 });
	await audience.locator(SHOW_STAGE).first().waitFor({ timeout: 60_000 });
	await expect.poll(() => presentingStageText(audience), { timeout: 30_000 }).not.toBe('');
	const first = await presentingStageText(audience);
	// The audience window only mirrors the presenter (issue #1138): it is marked for host
	// styling and mounts no slide-show toolbar of its own.
	await expect(audience.locator('[data-pptx-audience]').first()).toBeAttached();
	await expect(audience.locator('pptx-ui-present-toolbar')).toHaveCount(0);

	// The presenter moves on: the audience follows over the host's channel.
	const next = page.locator('[data-pptx-presenter-control="next"]').first();
	await expect
		.poll(
			async () => {
				await next.click({ force: true });
				return presentingStageText(audience);
			},
			{ timeout: 30_000, intervals: [500] },
		)
		.not.toBe(first);
	await audience.close();
});
