/** Insert > Audio > Record Audio, with a tone in place of the microphone. */
import { expect, test } from '@playwright/test';

import { loadDeck, ribbonTab, slideElements } from './support/deck';
import { pressShortcut } from './support/keyboard';

test.use({ viewport: { width: 1600, height: 900 } });

test('records the microphone into an audio object, one Undo step', async ({ page }) => {
	await page.addInitScript(() => {
		Object.defineProperty(navigator.mediaDevices, 'getUserMedia', {
			configurable: true,
			value: async () => {
				const context = new AudioContext();
				await context.resume();
				const tone = context.createOscillator();
				const out = context.createMediaStreamDestination();
				tone.connect(out);
				tone.start();
				// The sound plays from here on. On a busy machine its clock falls behind the wall clock.
				while (context.currentTime < 0.1) await new Promise((done) => setTimeout(done, 20));
				const from = context.currentTime;
				Object.assign(window, { __heard: () => context.currentTime - from });
				return out.stream;
			},
		});
	});
	await loadDeck(page);
	const before = await slideElements(page).count();
	await ribbonTab(page, 'Insert').click();
	await page
		.locator('[data-ribbon-control="insert.media.audio"]')
		.getByRole('button')
		.first()
		.click();
	await page.getByRole('menuitem', { name: 'Record Audio...' }).click();
	const dialog = page.locator('office-ui-dialog[open]');
	await expect(dialog.getByRole('heading', { name: 'Record Audio', exact: true })).toBeVisible();
	await dialog.getByRole('button', { name: 'Record', exact: true }).click();
	await expect(dialog.getByText('0:01', { exact: true })).toBeVisible();
	const stop = dialog.getByRole('button', { name: 'Stop and insert' });
	await expect(stop).toBeEnabled();
	await page.waitForFunction(
		() => (window as unknown as { __heard(): number }).__heard() > 1.5,
		undefined,
		{ timeout: 30_000 },
	);
	await stop.click();
	await expect(dialog).toHaveCount(0);
	await expect(slideElements(page)).toHaveCount(before + 1);

	// It is a real WAV sound that is not silent.
	const sound = await page.evaluate(async () => {
		const element = window.__pptxViewer
			.getSlides()[0]!
			.elements.find((entry) => entry.name === 'Recorded sound');
		if (element?.type !== 'media' || !element.mediaData) return undefined;
		const bytes = await (await fetch(element.mediaData)).arrayBuffer();
		const audio = await new OfflineAudioContext(1, 1, 24_000).decodeAudioData(bytes);
		const loudest = audio.getChannelData(0).reduce((most, value) => Math.max(most, value), 0);
		return { type: element.mediaMimeType, seconds: audio.duration, loudest };
	});
	expect(sound?.type).toBe('audio/wav');
	expect(sound!.seconds).toBeGreaterThan(1);
	expect(sound!.seconds).toBeLessThan(20);
	expect(sound!.loudest).toBeGreaterThan(0.1);

	await pressShortcut(page, 'ControlOrMeta+z');
	await expect(slideElements(page)).toHaveCount(before);
});
