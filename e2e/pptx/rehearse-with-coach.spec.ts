/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Slide Show > Rehearse with Coach: a dialog, the show with short tips, and a report. The voice is
 * a tone that the page makes itself: no test asks for a real microphone. The same in every binding.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { fixture, loadDeckAt, openRibbonTab } from './support/deck';

const DECK = fixture('designer.pptx');

interface CoachProbe {
	streams: MediaStream[];
	/** One entry for each time the browser was told to listen. */
	starts: Array<{ isLocal: unknown; lang: string }>;
	say?: (text: string) => void;
}
const probe = (page: Page) =>
	page.evaluate(() => {
		const { streams, starts } = (window as unknown as { coachProbe: CoachProbe }).coachProbe;
		const live = streams.flatMap((stream) => stream.getTracks());
		return {
			live: live.filter(({ readyState }) => readyState === 'live').length,
			isHeard: live.some(({ readyState, enabled }) => readyState === 'live' && enabled),
			starts,
		};
	});

/** A voice, or a refusal, and speech recognition as `speech` says. */
async function fake(
	page: Page,
	{ isRefused = false, speech }: { isRefused?: boolean; speech?: 'device' | 'online' },
): Promise<void> {
	await page.addInitScript(
		([refuses, kind]) => {
			const own: CoachProbe = { streams: [], starts: [] };
			Object.assign(window, { coachProbe: own });
			navigator.mediaDevices.getUserMedia = async () => {
				if (refuses) throw new DOMException('No', 'NotAllowedError');
				const context = new AudioContext();
				const voice = context.createOscillator();
				voice.frequency.value = 160;
				const out = context.createMediaStreamDestination();
				voice.connect(out);
				voice.start();
				own.streams.push(out.stream);
				return out.stream;
			};
			class Recognition extends EventTarget {
				lang = '';
				onresult: ((event: object) => void) | null = null;
				start(): void {
					own.starts.push({ isLocal: Reflect.get(this, 'processLocally'), lang: this.lang });
					own.say = (transcript) =>
						this.onresult?.({
							resultIndex: 0,
							results: [Object.assign([{ transcript }], { isFinal: true })],
						});
				}
				abort(): void {
					own.say = undefined;
				}
			}
			if (kind === 'device') {
				Object.defineProperty(Recognition.prototype, 'processLocally', {
					value: false,
					writable: true,
				});
				Object.assign(Recognition, { available: async () => 'available' });
			}
			for (const name of ['SpeechRecognition', 'webkitSpeechRecognition']) {
				Object.defineProperty(window, name, {
					value: kind ? Recognition : undefined,
					configurable: true,
				});
			}
		},
		[isRefused, speech] as const,
	);
}

const command = (page: Page) =>
	page.locator('[data-ribbon-control="slideShow.setUp.rehearseWithCoach"]').first();
const start = (page: Page) => page.locator('pptx-ui-coach-start office-ui-dialog');
const report = (page: Page) => page.locator('pptx-ui-coach-report office-ui-dialog');
const bar = (page: Page) => page.locator('pptx-ui-coach-bar');

async function open(page: Page, coach?: object): Promise<void> {
	const query = coach
		? `?customization=${encodeURIComponent(JSON.stringify({ coach: { ...coach } }))}`
		: '';
	await loadDeckAt(page, `/${query}`, DECK);
	await openRibbonTab(page, 'Slide Show');
}

async function startRehearsal(page: Page): Promise<void> {
	await start(page).getByRole('button', { name: 'Start rehearsing' }).click();
	await expect(bar(page).getByRole('status')).toHaveText('Listening...');
}

test.describe('Rehearse with Coach', () => {
	test('listens to the sound during the show and ends with a report', async ({ page }) => {
		await fake(page, {});
		await open(page);
		const requests: string[] = [];
		page.on('request', (request) => requests.push(request.url()));
		await command(page).click();
		await expect(start(page)).toContainText('never records');
		await expect(start(page)).toContainText('cannot be recognized on the device');
		expect((await probe(page)).live).toBe(0);
		await startRehearsal(page);
		expect((await probe(page)).live).toBe(1);
		// A press on the bar is no click on the slide, and the keys of the show still work after it.
		await bar(page).getByRole('button', { name: 'Pause' }).click();
		await expect(bar(page).getByRole('status')).toHaveText('Paused');
		await bar(page).getByRole('button', { name: 'Continue' }).click();
		await page.keyboard.press('PageDown');
		await page.waitForTimeout(500);
		await bar(page).getByRole('button', { name: 'Stop and show the report' }).click();
		await expect(report(page)).toBeVisible();
		await expect(bar(page)).toHaveCount(0);
		expect((await probe(page)).live).toBe(0);
		await expect(report(page).locator('[data-section="summary"]')).toContainText('Slides: 2');
		await expect(report(page).locator('[data-section="fillers"]')).toContainText(
			'words were not recognized',
		);
		await expect(report(page)).toContainText('The report is not kept');
		const { origin } = new URL(page.url());
		expect(requests.filter((url) => !/^(?:blob|data):/u.test(url))).toEqual(
			requests.filter((url) => url.startsWith(origin)),
		);
		await page.keyboard.press('Escape');
		await expect(report(page)).toHaveCount(0);
	});

	test('says why it cannot listen and starts no show', async ({ page }) => {
		await fake(page, { isRefused: true });
		await open(page);
		await command(page).click();
		await start(page).getByRole('button', { name: 'Start rehearsing' }).click();
		await expect(start(page).getByRole('alert')).toContainText('The microphone is blocked');
		await expect(bar(page)).toHaveCount(0);
		await page.keyboard.press('Escape');
		await expect(start(page)).toHaveCount(0);
	});

	test('gives tips on words that the browser recognizes on the device', async ({ page }) => {
		await fake(page, { speech: 'device' });
		await open(page);
		await command(page).click();
		await expect(start(page)).toContainText('Words are recognized on this device');
		await startRehearsal(page);
		await expect.poll(async () => (await probe(page)).starts).toHaveLength(1);
		expect((await probe(page)).starts[0]?.isLocal).toBe(true);
		await page.evaluate(() =>
			(window as unknown as { coachProbe: CoachProbe }).coachProbe.say?.('um this um is um it'),
		);
		await expect(bar(page)).toContainText('Try to leave out "um"');
		await page.keyboard.press('Escape');
		await expect(report(page)).toBeVisible();
		await report(page).getByRole('button', { name: 'Rehearse again' }).click();
		await expect(start(page)).toBeVisible();
	});

	test('takes a break while its tab is hidden', async ({ page }) => {
		await fake(page, { speech: 'device' });
		await open(page);
		await command(page).click();
		await expect(start(page)).toContainText('Words are recognized on this device');
		await startRehearsal(page);
		const setHidden = (isHidden: boolean) =>
			page.evaluate((value) => {
				Object.defineProperty(document, 'visibilityState', {
					configurable: true,
					get: () => (value ? 'hidden' : 'visible'),
				});
				document.dispatchEvent(new Event('visibilitychange'));
			}, isHidden);
		await setHidden(true);
		await expect(bar(page).getByRole('status')).toHaveText('Paused');
		expect((await probe(page)).isHeard).toBe(false);
		await setHidden(false);
		await expect(bar(page).getByRole('status')).toHaveText('Listening...');
		expect((await probe(page)).isHeard).toBe(true);
		expect((await probe(page)).starts.every(({ isLocal }) => isLocal === true)).toBe(true);
		await page.keyboard.press('Escape');
		await expect(report(page)).toBeVisible();
	});

	test('stops listening before the question about ink, and reports after it', async ({ page }) => {
		await fake(page, {});
		await open(page);
		await command(page).click();
		await startRehearsal(page);
		await page.keyboard.press('Control+p');
		await page.mouse.move(500, 400);
		await page.mouse.down();
		await page.mouse.move(600, 440, { steps: 5 });
		await page.mouse.move(700, 420, { steps: 5 });
		await page.mouse.up();
		await bar(page).getByRole('button', { name: 'Stop and show the report' }).click();
		const discard = page.getByRole('button', { name: /^Discard/u });
		await expect(discard).toBeVisible();
		await expect(bar(page)).toHaveCount(0);
		await expect.poll(async () => (await probe(page)).live).toBe(0);
		await expect(report(page)).toHaveCount(0);
		await discard.click();
		await expect(report(page)).toBeVisible();
	});

	test('never uses online recognition by itself', async ({ page }) => {
		await fake(page, { speech: 'online' });
		await open(page);
		await command(page).click();
		await expect(start(page).getByRole('checkbox')).toHaveCount(1);
		await startRehearsal(page);
		await page.waitForTimeout(500);
		expect((await probe(page)).starts).toEqual([]);
		await page.keyboard.press('Escape');
		await expect(report(page)).toBeVisible();
	});

	test('asks for online recognition each time when the host allows it', async ({ page }) => {
		await fake(page, { speech: 'online' });
		await open(page, { allowsOnlineSpeech: true });
		await command(page).click();
		const online = start(page).getByRole('checkbox', { name: /online speech recognition/u });
		await expect(online).not.toBeChecked();
		await online.check();
		await expect(start(page)).toContainText('sent to the maker of this browser');
		await startRehearsal(page);
		await expect.poll(async () => (await probe(page)).starts.length).toBe(1);
		await page.keyboard.press('Escape');
		await report(page).getByRole('button', { name: 'Rehearse again' }).click();
		// Asked for anew each time.
		await expect(online).not.toBeChecked();
	});

	test('is not there when the host turns it off', async ({ page }) => {
		await open(page, { enabled: false });
		const setUp = page.locator('[data-ribbon-control="slideShow.setUp.setUpSlideShow"]').first();
		await expect(setUp).toBeVisible();
		await expect(command(page)).toBeHidden();
	});
});
