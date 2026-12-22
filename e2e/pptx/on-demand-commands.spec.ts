/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright owns test and expect */
/**
 * Commands whose code loads on first use, when that download fails: the reader is told and Retry
 * loads it. The unit tests cover every command; this checks that a browser fetches a module again
 * after a failure, in each framework demo.
 */
import { expect, test } from '@playwright/test';

import { fixture, loadDeck, ribbon } from './support/deck';
import { selectRibbonTab } from './support/render-ready';

test.use({ viewport: { width: 1440, height: 900 } });

test('the Notes Page opens after a failed download and a retry', async ({ page }) => {
	let blocked = 0;
	await page.route(/\/on-demand(?!-loader)[^/]*\.(?:ts|m?js)(?:\?|$)/u, async (route) => {
		blocked += 1;
		await (blocked === 1 ? route.abort() : route.continue());
	});
	await loadDeck(page, fixture('sample-deck.pptx'));
	expect(blocked).toBe(0);
	await selectRibbonTab(page, 'View');
	await ribbon(page)
		.locator('[data-ribbon-control="view.presentationViews.notesPage"]')
		.getByRole('button')
		.click();
	const message = page.getByRole('alertdialog').or(page.getByRole('dialog'));
	await expect(message).toContainText('could not be loaded');
	await page.getByRole('button', { name: 'Retry', exact: true }).click();
	await expect(page.locator('pptx-ui-notes-page').getByRole('textbox')).toBeVisible();
	expect(blocked).toBeGreaterThan(1);
});
