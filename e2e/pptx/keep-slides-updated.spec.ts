/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Keep Slides Updated: others change a OneDrive deck while it is presented. The slide show goes on
 * with the change, or offers it when the setting is off, and the audience window follows. The same
 * in every binding. Graph is a test-only stand-in.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { openRibbonTab, thumbnail } from './support/deck';
import {
	changeRemotely,
	LAST_SLIDE,
	openReview,
	thankYou,
	TITLE_SLIDE,
} from './support/onedrive-review';
import { SHOW_STAGE, startPresenting, stopPresenting, waitForShowSettled } from './support/show';
import { presentingStageText } from './support/slide-text';

const shown = (page: Page) => presentingStageText(page, 400);
const quarter = (text: string) => (xml: string) => xml.replace(/Q\d 2026/u, text);
const setting = (page: Page) =>
	page
		.locator('pptx-ui-slide-show-options')
		.getByRole('checkbox', { name: 'Keep Slides Updated' })
		.first();
const dialogSetting = (page: Page) =>
	page.locator('pptx-ui-keep-slides-updated').getByRole('checkbox');
const ARRIVES = { timeout: 40_000 };

async function openPresenterView(page: Page): Promise<void> {
	await startPresenting(page);
	await page.mouse.move(700, 660);
	await page.mouse.move(702, 658);
	await page.locator('[data-pptx-present-control="presenter-view"]').first().click({ force: true });
	await page.locator('[data-pptx-presenter-control]').first().waitFor();
}

test.describe('Keep Slides Updated', () => {
	test.setTimeout(150_000);

	test('a change appears in the slide show, which stays on its slide', async ({ page }) => {
		const cloud = await openReview(page);
		await startPresenting(page);
		await changeRemotely(cloud, { [TITLE_SLIDE]: quarter('Q3 2026'), [LAST_SLIDE]: thankYou });
		await expect.poll(() => shown(page), ARRIVES).toContain('Q3 2026');
		await page.keyboard.press('ArrowRight');
		await waitForShowSettled(page);
		await expect.poll(() => shown(page)).toContain('Agenda');
		await stopPresenting(page);
	});

	test('switched off, the newer version waits for Update Slides', async ({ page }) => {
		const cloud = await openReview(page);
		await openRibbonTab(page, 'Slide Show');
		await expect(setting(page)).toBeChecked();
		await setting(page).focus();
		await page.keyboard.press('Space');
		await expect(setting(page)).not.toBeChecked();

		await startPresenting(page);
		await changeRemotely(cloud, { [TITLE_SLIDE]: quarter('Q3 2026') });
		const update = page
			.locator('pptx-ui-present-toolbar')
			.locator('[data-pptx-live-show="update-slides"]');
		await expect(update).toBeVisible(ARRIVES);
		await expect(page.locator('pptx-ui-present-toolbar .live-status')).toHaveText(
			'A newer version of the slides is ready',
		);
		expect(await shown(page)).toContain('Q2 2026');
		// The keys of the slide show do not take the button's.
		await update.focus();
		await page.keyboard.press('Enter');
		await expect.poll(() => shown(page), ARRIVES).toContain('Q3 2026');
		await expect(update).toBeHidden();
		await stopPresenting(page);
	});

	test('the audience window follows, and Presenter View has the setting', async ({ page }) => {
		const cloud = await openReview(page);
		await openPresenterView(page);
		const popup = page.waitForEvent('popup');
		await page.locator('[data-pptx-presenter-control="audience"]').first().click({ force: true });
		const audience = await popup;
		await audience.locator(SHOW_STAGE).first().waitFor({ timeout: 60_000 });
		await expect.poll(() => shown(audience), ARRIVES).toContain('Q2 2026');

		await changeRemotely(cloud, { [TITLE_SLIDE]: quarter('Q3 2026') });
		await expect.poll(() => shown(audience), ARRIVES).toContain('Q3 2026');

		const strip = page.locator('pptx-ui-presenter-console');
		const toggle = strip.getByRole('button', { name: 'Keep Slides Updated' });
		await expect(toggle).toHaveAttribute('aria-pressed', 'true');
		await toggle.focus();
		await page.keyboard.press('Space');
		await expect(toggle).toHaveAttribute('aria-pressed', 'false');
		await changeRemotely(cloud, { [TITLE_SLIDE]: quarter('Q4 2026') });
		await strip.getByRole('button', { name: 'Update Slides' }).click(ARRIVES);
		await expect.poll(() => shown(audience), ARRIVES).toContain('Q4 2026');
		await audience.close();
	});

	test('Set Up Slide Show takes the setting over with OK only', async ({ page }) => {
		await openReview(page);
		await openRibbonTab(page, 'Slide Show');
		const open = () =>
			page
				.getByRole('button', { name: /set up slide show/iu })
				.first()
				.click();
		await open();
		await expect(dialogSetting(page)).toBeChecked();
		await dialogSetting(page).click();
		await page.getByRole('button', { name: 'Cancel', exact: true }).last().click();
		await expect(setting(page)).toBeChecked();
		await open();
		await expect(dialogSetting(page)).toBeChecked();
		await dialogSetting(page).click();
		await page.getByRole('button', { name: 'OK', exact: true }).last().click();
		await expect(setting(page)).not.toBeChecked();
	});

	test('without AutoSave the setting says why it cannot be used', async ({ page }) => {
		await openReview(page, { isLive: false });
		await openRibbonTab(page, 'Slide Show');
		await expect(setting(page)).toBeDisabled();
		await expect(setting(page)).not.toBeChecked();
		await expect(setting(page)).toHaveAttribute('aria-description', /AutoSave/u);
		await expect(thumbnail(page, 1)).toBeVisible();
	});
});
