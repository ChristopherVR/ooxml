/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Live captions of a slide show: every command that turns them on makes the microphone listen, they
 * reach the audience window, and a host can turn them off altogether, `J` included. The same in
 * every binding. A stand-in replaces the browser's speech recognition, so no sound is recorded.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { loadDeckAt, openRibbonTab, SAMPLE_DECK } from './support/deck';
import { startPresenting, stopPresenting } from './support/show';

const SPOKEN = 'Welcome to the review';

/** Recognizes {@link SPOKEN} as soon as it listens, and counts who is listening. */
function installSpeech(text: string): void {
	const scope = window as unknown as Record<string, unknown> & { listening: number };
	scope.listening = 0;
	class Speech {
		onresult?: (event: unknown) => void;
		private timer = 0;
		start(): void {
			scope.listening += 1;
			this.timer = window.setTimeout(
				() => this.onresult?.({ resultIndex: 0, results: [[{ transcript: text }]] }),
				50,
			);
		}
		stop(): void {
			window.clearTimeout(this.timer);
			scope.listening -= 1;
		}
	}
	scope['SpeechRecognition'] = Speech;
	scope['webkitSpeechRecognition'] = Speech;
}

const listening = (page: Page) =>
	page.evaluate(() => (window as unknown as { listening: number }).listening);

async function open(page: Page, customization?: object): Promise<void> {
	await page.context().addInitScript(installSpeech, SPOKEN);
	const query = customization
		? `?customization=${encodeURIComponent(JSON.stringify(customization))}`
		: '';
	await loadDeckAt(page, `/${query}`, SAMPLE_DECK);
}

const command = (page: Page) =>
	page.locator('[data-ribbon-control="slideShow.captions.subtitles"]').first();

async function openPresenterView(page: Page): Promise<void> {
	await page.mouse.move(700, 660);
	await page.mouse.move(702, 658);
	await page.locator('[data-pptx-present-control="presenter-view"]').first().click({ force: true });
	await page.locator('[data-pptx-presenter-control]').first().waitFor();
}

test.describe('Live captions', () => {
	test('Subtitles set before the show listens from its first slide on', async ({ page }) => {
		await open(page);
		await openRibbonTab(page, 'Slide Show');
		await command(page).click();
		expect(await listening(page)).toBe(0);
		await startPresenting(page);
		await expect(page.getByText(SPOKEN).first()).toBeVisible();
		expect(await listening(page)).toBe(1);
		await stopPresenting(page);
		expect(await listening(page)).toBe(0);
	});

	test('Set Up Slide Show turns them on, J off and on again', async ({ page }) => {
		await open(page);
		await openRibbonTab(page, 'Slide Show');
		await page.locator('[data-ribbon-control="slideShow.setUp.setUpSlideShow"]').first().click();
		await page.getByText('Show subtitles / captions').click();
		await page.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(command(page)).toHaveAttribute('checked', /.*/u);
		await startPresenting(page);
		await expect.poll(() => listening(page)).toBe(1);
		await page.keyboard.press('j');
		await expect.poll(() => listening(page)).toBe(0);
		await expect(page.getByText(SPOKEN)).toHaveCount(0);
		await page.keyboard.press('j');
		await expect(page.getByText(SPOKEN).first()).toBeVisible();
		await stopPresenting(page);
	});

	test('Captions in Presenter View reaches the audience window', async ({ page }) => {
		await open(page);
		await startPresenting(page);
		await openPresenterView(page);
		const opened = page.waitForEvent('popup');
		await page.locator('[data-pptx-presenter-control="audience"]').first().click({ force: true });
		const audience = await opened;
		const captions = page.locator('[data-pptx-presenter-control="captions"]').first();
		await captions.click();
		await expect(captions).toHaveAttribute('aria-pressed', 'true');
		await expect(page.getByText(SPOKEN).first()).toBeVisible();
		await expect(audience.getByText(SPOKEN).first()).toBeVisible({ timeout: 60_000 });
		expect(await listening(page)).toBe(1);
		expect(await listening(audience)).toBe(0);
		await captions.click();
		await expect(audience.getByText(SPOKEN)).toHaveCount(0);
		expect(await listening(page)).toBe(0);
	});

	test('a host turns them off everywhere', async ({ page }) => {
		await open(page, { captions: { enabled: false } });
		await openRibbonTab(page, 'Slide Show');
		await expect(command(page)).toBeHidden();
		await page.locator('[data-ribbon-control="slideShow.setUp.setUpSlideShow"]').first().click();
		await expect(page.getByText('Show without animation')).toBeVisible();
		await expect(page.getByText('Show subtitles / captions')).toHaveCount(0);
		await page.getByRole('button', { name: 'Cancel', exact: true }).click();
		await startPresenting(page);
		await page.keyboard.press('j');
		await openPresenterView(page);
		await expect(page.locator('[data-pptx-presenter-control="captions"]')).toHaveCount(0);
		expect(await listening(page)).toBe(0);
	});
});
