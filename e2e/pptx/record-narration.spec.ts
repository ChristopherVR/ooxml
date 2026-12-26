/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Record > From Beginning and From Current Slide: what is said on each slide while the show runs is
 * kept on that slide, and Record > Clear Recording takes it away again. The voice is a tone that the
 * page makes itself: no test asks for a real microphone. The same in every binding.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';

import { fixture, loadDeckAt, openRibbonTab } from './support/deck';

const DECK = fixture('designer.pptx');

/** A voice, or a refusal. */
async function fake(page: Page, isRefused = false): Promise<void> {
	await page.addInitScript((refuses) => {
		const streams: MediaStream[] = [];
		Object.assign(window, { voices: streams });
		navigator.mediaDevices.getUserMedia = async () => {
			if (refuses) throw new DOMException('No', 'NotAllowedError');
			const context = new AudioContext();
			const voice = context.createOscillator();
			const out = context.createMediaStreamDestination();
			voice.connect(out);
			voice.start();
			streams.push(out.stream);
			return out.stream;
		};
	}, isRefused);
}
const live = (page: Page) =>
	page.evaluate(
		() =>
			(window as unknown as { voices: MediaStream[] }).voices
				.flatMap((stream) => stream.getTracks())
				.filter(({ readyState }) => readyState === 'live').length,
	);

const command = (page: Page, id: string) =>
	page.locator(`[data-ribbon-control="record.${id}"]`).first();
const start = (page: Page) => page.locator('pptx-ui-narration-start office-ui-dialog');
const result = (page: Page) => page.locator('pptx-ui-narration-result office-ui-dialog');
const bar = (page: Page) => page.locator('pptx-ui-coach-bar');

/** What the saved file has: a narration, and a time to go on, for each of the first slides. */
async function saved(page: Page): Promise<Array<[isNarrated: boolean, isTimed: boolean]>> {
	const base64 = await page.evaluate(async () => {
		type Handle = { getContent: () => Promise<Uint8Array> };
		const own = (window as unknown as { __pptxViewer: Handle | (() => Handle) }).__pptxViewer;
		const bytes = await (typeof own === 'function' ? own() : own).getContent();
		let text = '';
		for (const byte of bytes) text += String.fromCharCode(byte);
		return btoa(text);
	});
	const zip = await JSZip.loadAsync(base64, { base64: true });
	return Promise.all(
		[1, 2].map(async (number) => {
			const xml = await zip.file(`ppt/slides/slide${number}.xml`)!.async('string');
			return [/<p:audio isNarration="1"/u.test(xml), /advTm="\d+"/u.test(xml)] as const;
		}),
	) as Promise<Array<[boolean, boolean]>>;
}

async function record(page: Page): Promise<void> {
	await openRibbonTab(page, 'Record');
	await command(page, 'record.fromBeginning').click();
	await start(page).getByRole('button', { name: 'Start recording' }).click();
	await expect(bar(page).getByRole('status')).toHaveText('Recording');
}

test.describe('Record a narration', () => {
	test('keeps what is said on each slide in one step, and clears it', async ({ page }) => {
		await fake(page);
		await loadDeckAt(page, '/', DECK);
		const requests: string[] = [];
		page.on('request', (request) => requests.push(request.url()));
		await record(page);
		expect(await live(page)).toBe(1);
		await bar(page).getByRole('button', { name: 'Pause' }).click();
		await expect(bar(page).getByRole('status')).toHaveText('Paused');
		await bar(page).getByRole('button', { name: 'Continue' }).click();
		await page.waitForTimeout(1500);
		await page.keyboard.press('PageDown');
		await page.waitForTimeout(1500);
		await bar(page).getByRole('button', { name: 'Stop recording' }).click();
		await expect(result(page)).toContainText('Slide 2:');
		await expect(bar(page)).toHaveCount(0);
		expect(await live(page)).toBe(0);
		await result(page).getByRole('button', { name: 'Keep' }).click();
		await expect(result(page)).toHaveCount(0);
		const both = [
			[true, true],
			[true, true],
		];
		const none = [
			[false, false],
			[false, false],
		];
		await expect.poll(() => saved(page)).toEqual(both);
		const { origin } = new URL(page.url());
		expect(
			requests.filter((url) => !/^(?:blob|data):/u.test(url) && !url.startsWith(origin)),
		).toEqual([]);

		await page.keyboard.press('Control+z');
		await expect.poll(() => saved(page)).toEqual(none);
		await page.keyboard.press('Control+y');
		await expect.poll(() => saved(page)).toEqual(both);

		// A show may have built the ribbon anew, on its first tab.
		await openRibbonTab(page, 'Record');
		await command(page, 'manage.clear').click();
		await page.getByRole('button', { name: 'Clear Narrations on All Slides' }).click();
		await expect
			.poll(() => saved(page))
			.toEqual([
				[false, true],
				[false, true],
			]);
		await command(page, 'manage.clear').click();
		await page.getByRole('button', { name: 'Clear Timings on All Slides' }).click();
		await expect.poll(() => saved(page)).toEqual(none);
	});

	test('plays a slide with effects on clicks in the time it was recorded in', async ({ page }) => {
		await fake(page);
		await loadDeckAt(page, '/', fixture('smartart-build-reveal.pptx'));
		await record(page);
		await page.waitForTimeout(3000);
		await bar(page).getByRole('button', { name: 'Stop recording' }).click();
		await expect(result(page)).toContainText('Slide 1:');
		await page.keyboard.press('Enter');
		await expect(result(page)).toHaveCount(0);
		await page.keyboard.press('F5');
		await expect.poll(() => page.locator('audio').count()).toBeGreaterThan(0);
		// Three effects that wait for a click would take four times as long.
		await expect(page.getByText('End of slide show').first()).toBeVisible({ timeout: 8000 });
	});

	test('says so when the microphone is gone, and keeps the slides before', async ({ page }) => {
		await fake(page);
		await loadDeckAt(page, '/', DECK);
		await record(page);
		await page.waitForTimeout(1500);
		await page.evaluate(() => {
			const [track] = (window as unknown as { voices: MediaStream[] }).voices[0]!.getTracks();
			track!.stop();
			// A page that stops a track itself is not told of it; an unplugged microphone is.
			track!.dispatchEvent(new Event('ended'));
		});
		await page.keyboard.press('PageDown');
		await page.waitForTimeout(1200);
		await page.keyboard.press('Escape');
		await expect(result(page)).toContainText('The microphone is gone');
		await expect(result(page)).toContainText('Slide 1:');
		await expect(result(page)).not.toContainText('Slide 2:');
		await page.keyboard.press('Enter');
		await expect
			.poll(() => saved(page))
			.toEqual([
				[true, true],
				[false, false],
			]);
	});

	test('starts no show without a microphone', async ({ page }) => {
		await fake(page, true);
		await loadDeckAt(page, '/', DECK);
		await openRibbonTab(page, 'Record');
		await command(page, 'record.fromBeginning').click();
		await start(page).getByRole('button', { name: 'Start recording' }).click();
		await expect(start(page).getByRole('alert')).not.toBeEmpty();
		await expect(bar(page)).toHaveCount(0);
	});
});
