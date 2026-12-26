/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Record > Cameo > Record camera clip puts the clip in the place and shape of the Cameo of the
 * slide, and Record > Reset to Cameo turns it back. The page draws its own camera picture: no test
 * asks for a real one. The same in every binding.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { fixture, loadDeckAt, openRibbonTab } from './support/deck';

async function fakeCamera(page: Page): Promise<void> {
	await page.addInitScript(() => {
		navigator.mediaDevices.getUserMedia = async () => {
			const canvas = Object.assign(document.createElement('canvas'), { width: 640, height: 360 });
			const context = canvas.getContext('2d')!;
			setInterval(() => {
				context.fillStyle = `hsl(${Date.now() / 10}, 80%, 50%)`;
				context.fillRect(0, 0, 640, 360);
			}, 30);
			return canvas.captureStream(30);
		};
	});
}

const command = (page: Page, id: string) =>
	page.locator(`[data-ribbon-control="record.${id}"]`).first();
const dialog = (page: Page) => page.locator('office-ui-dialog[open]');

test('records the camera into the Cameo of the slide and turns it back', async ({ page }) => {
	await fakeCamera(page);
	await loadDeckAt(page, '/', fixture('designer.pptx'));
	await openRibbonTab(page, 'Record');
	await command(page, 'camera.cameo').click();
	await dialog(page).getByRole('button', { name: 'Current Slide', exact: true }).click();
	const cameo = page.locator('[data-pptx-viewport] pptx-ui-cameo-preview');
	await expect(cameo).toHaveCount(1);
	const place = (await cameo.boundingBox())!;

	await command(page, 'camera.cameo').click();
	await dialog(page).getByRole('button', { name: 'Record camera clip' }).click();
	await expect(dialog(page)).toContainText('takes the place, shape and style of the Cameo');
	await dialog(page).getByRole('button', { name: 'Record', exact: true }).click();
	await expect(dialog(page).getByRole('status')).toHaveText('Recording');
	await page.waitForTimeout(1000);
	await dialog(page).getByRole('button', { name: 'Stop and insert' }).click();
	await expect(dialog(page)).toHaveCount(0);
	await expect(cameo).toHaveCount(0);

	const clip = page.locator('[data-pptx-viewport] video[poster]').first();
	await expect
		.poll(() => clip.evaluate((video: HTMLVideoElement) => video.videoWidth - video.videoHeight))
		.toBe(0);
	expect(await clip.evaluate((video) => getComputedStyle(video).clipPath)).toContain('ellipse');
	const box = (await clip.boundingBox())!;
	expect(Math.abs(box.x - place.x) + Math.abs(box.width - place.width)).toBeLessThan(3);

	await command(page, 'manage.reset').click();
	await dialog(page).getByRole('button', { name: 'All Slides', exact: true }).click();
	await expect(cameo).toHaveCount(1);
	await expect(clip).toHaveCount(0);
	// The command has nothing left to do, and the keyboard still works.
	await expect
		.poll(() => page.evaluate(() => document.activeElement !== document.body))
		.toBeTruthy();
	await page.keyboard.press('Control+z');
	await expect(clip).toHaveCount(1);
});
