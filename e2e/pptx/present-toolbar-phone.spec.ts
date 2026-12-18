/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * Does the slide-show toolbar fit a PHONE in all five bindings?
 *
 * The full show toolbar is about 650px wide with a mouse and 750px with touch-sized
 * targets. On a 412px phone it ran off both edges, so its Presenter View and End
 * buttons could not be tapped, and focusing Presenter View scrolled the show's
 * clipped root sideways by about 169px in Vue and Svelte, moving the whole show
 * off the left edge. The shared toolbar now keeps navigation, Presenter View and
 * End on the bar and folds the other tools into a More panel on a narrow screen,
 * and every show root clips instead of scrolling.
 *
 * Also here: the show starts on a LANDSCAPE phone. React opened its slides pane at
 * load there (its default read the width alone, and a landscape phone is wider
 * than the mobile breakpoint), and the mobile chrome draws that pane as a
 * full-screen sheet over the Present button.
 *
 * Run: bunx playwright test present-toolbar-phone
 */
import { devices, expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { fixture, loadDeckAt } from './support/deck';
import { acrossFrameworks } from './support/parity';
import { waitForShowSettled } from './support/show';

test.setTimeout(120_000);

const DECK = fixture('linked-textbox.pptx');
const PHONE = devices['Pixel 7'];
const LANDSCAPE = devices['Pixel 7 landscape'];

async function startShow(page: Page, origin: string): Promise<void> {
	await loadDeckAt(page, origin, DECK);
	await page
		.getByRole('button', { name: /^present$|slide show/iu })
		.first()
		.click();
	await waitForShowSettled(page);
}

/** Wake the auto-hiding bar with the pointer, as a presenter would. */
async function wakeToolbar(page: Page): Promise<void> {
	const view = page.viewportSize() ?? { width: 412, height: 839 };
	const x = Math.round(view.width / 2);
	const y = Math.round(view.height - 40);
	await page.mouse.move(x, y);
	await page.mouse.move(x + 1, y - 2);
	await page.locator('[data-pptx-present-control="presenter-view"]').first().waitFor();
	await waitForShowSettled(page);
}

/** Every ancestor of the toolbar (and the page) that has scrolled sideways. */
async function sidewaysScroll(page: Page): Promise<string[]> {
	return page.evaluate(() => {
		const scrolled: string[] = [];
		const host = document.querySelector('[data-pptx-present-toolbar]');
		for (let node: Element | null = host; node; node = node.parentElement) {
			if (node.scrollLeft !== 0) {
				scrolled.push(`${node.tagName.toLowerCase()}.${node.className} by ${node.scrollLeft}px`);
			}
		}
		if (window.scrollX !== 0) {
			scrolled.push(`the window by ${window.scrollX}px`);
		}
		return scrolled;
	});
}

test.describe('cross-binding show toolbar on a phone', () => {
	test(
		'the toolbar fits a 412px phone and Presenter View is reachable without scrolling',
		{ tag: '@cross-binding' },
		async ({ browser }, testInfo) => {
			const results = await acrossFrameworks(
				browser,
				testInfo,
				async (page, origin) => {
					await startShow(page, origin);
					await wakeToolbar(page);
					const bar = await page.locator('[data-pptx-present-toolbar]').first().boundingBox();
					const presenter = page.locator('[data-pptx-present-control="presenter-view"]').first();
					const presenterBox = await presenter.boundingBox();
					await presenter.focus();
					const afterFocus = await sidewaysScroll(page);
					// The folded tools open from More, inside the screen.
					await page.locator('[data-pptx-present-more]').first().click();
					const pen = page.locator('[data-pptx-present-control="pen"]').first();
					await expect(pen).toBeVisible();
					const panel = await page.locator('[data-pptx-present-more-panel]').first().boundingBox();
					// A real tap on Presenter View opens the console.
					await page.locator('[data-pptx-present-more]').first().click();
					await presenter.tap();
					await page.locator('[data-pptx-presenter-control]').first().waitFor();
					return {
						width: page.viewportSize()?.width ?? 0,
						bar,
						presenterBox,
						panel,
						afterFocus,
						afterOpen: await sidewaysScroll(page),
					};
				},
				{ device: PHONE },
			);

			const problems: string[] = [];
			const inside = (box: { x: number; width: number } | null, width: number) =>
				box !== null && box.x >= -1 && box.x + box.width <= width + 1;
			const describe = (box: { x: number; width: number } | null) =>
				box ? `${Math.round(box.x)}..${Math.round(box.x + box.width)}` : 'no box';
			for (const { framework, value } of results) {
				if (!inside(value.bar, value.width)) {
					problems.push(
						`${framework.name}: the toolbar spans ${describe(value.bar)} on a ${value.width}px screen`,
					);
				}
				if (!inside(value.presenterBox, value.width)) {
					problems.push(
						`${framework.name}: Presenter View sits at ${describe(value.presenterBox)}, off the ${value.width}px screen`,
					);
				}
				if (!inside(value.panel, value.width)) {
					problems.push(
						`${framework.name}: the More panel spans ${describe(value.panel)} on a ${value.width}px screen`,
					);
				}
				for (const scrolled of [...value.afterFocus, ...value.afterOpen]) {
					problems.push(`${framework.name}: the show scrolled sideways (${scrolled})`);
				}
			}
			expect(problems.join('\n')).toBe('');
		},
	);

	test(
		'the show starts on a landscape phone',
		{ tag: '@cross-binding' },
		async ({ browser }, testInfo) => {
			const results = await acrossFrameworks(
				browser,
				testInfo,
				async (page, origin) => {
					await loadDeckAt(page, origin, DECK);
					// Nothing covers the Present button at load: a real (unforced) click reaches it.
					await page
						.getByRole('button', { name: /^present$|slide show/iu })
						.first()
						.click({ timeout: 10_000 });
					try {
						await waitForShowSettled(page, 15_000);
						return true;
					} catch {
						return false;
					}
				},
				{ device: LANDSCAPE },
			);
			const problems = results
				.filter(({ value }) => !value)
				.map(({ framework }) => `${framework.name}: Present did not start the show in landscape`);
			expect(problems.join('\n')).toBe('');
		},
	);
});
