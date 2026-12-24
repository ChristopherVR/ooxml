/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Somebody else saves the OneDrive deck that is open in the viewer. Separate changes are combined and
 * shown at the same slide; both moving one shape opens the conflict dialog, and nothing is written
 * before the user chose. The same in every binding. AutoSave is off, so that nothing is shown or
 * stored before Save; `live-changes.spec.ts` has it on. Graph is a test-only stand-in.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import type { PowerPointViewerAPI } from 'pptx-viewer-shared';

import { combinedNotice, saveConflict } from '../docx/save-conflict';
import {
	changeRemotely,
	LAST_SLIDE,
	lastSlideText,
	moveTo,
	openReview,
	thankYou,
	TITLE_SLIDE,
} from './support/onedrive-review';

declare global {
	interface Window {
		/** Public component handle exposed by each development demo. */
		__pptxViewer: PowerPointViewerAPI;
	}
}

/** Where the title slide's shape with `text` is, whichever slide is showing. */
const leftOf = (page: Page, text: string) =>
	page.evaluate((wanted) => {
		const shape = window.__pptxViewer
			.getSlide(0)!
			.elements.find((element) => 'text' in element && element.text?.trim() === wanted);
		return shape && Math.round(shape.x);
	}, text);
async function move(page: Page, text: string, x: number) {
	const id = await page.evaluate((wanted) => {
		const viewer = window.__pptxViewer;
		viewer.setActiveSlideIndex(0);
		return viewer
			.getSlide(0)!
			.elements.find((element) => 'text' in element && element.text?.trim() === wanted)!.id;
	}, text);
	await page.waitForTimeout(300);
	await page.evaluate(([shape, left]) => window.__pptxViewer.updateElement(shape, { x: left }), [
		id,
		x,
	] as const);
	await expect.poll(() => leftOf(page, text)).toBe(x);
}
const save = (page: Page) =>
	page.getByRole('button', { name: 'Save', exact: true }).first().click();
const isDirty = (page: Page) => page.evaluate(() => window.__pptxViewer.isDirty());

test.describe('saving a OneDrive deck that others changed too', () => {
	test('a version is chosen for a shape both moved, and the viewer shows the result', async ({
		page,
	}) => {
		const cloud = await openReview(page, { isLive: false });
		await move(page, 'Product Overview', 40);
		await changeRemotely(cloud, {
			[TITLE_SLIDE]: moveTo('Product Overview', 90),
			[LAST_SLIDE]: thankYou,
		});
		await save(page);
		const conflict = saveConflict(page);
		await expect(conflict.dialog).toBeVisible({ timeout: 30_000 });

		// Keeping on editing leaves everything as it was.
		await page.keyboard.press('Escape');
		await expect(conflict.dialog).toHaveCount(0);
		await expect.poll(() => isDirty(page)).toBe(true);
		expect(cloud.writes).toStrictEqual([]);

		await save(page);
		await conflict.action('choose').click();
		await expect(conflict.overlaps).toHaveCount(1);
		await conflict.overlaps.locator('input[value="mine"]').check();
		await conflict.apply.click();
		await expect(combinedNotice(page)).toBeVisible({ timeout: 30_000 });
		await expect(conflict.dialog).toHaveCount(0);
		expect(cloud.writes).toStrictEqual(['mine']);
		expect(await lastSlideText(page)).toContain('Many thanks');
		expect(await leftOf(page, 'Product Overview')).toBe(40);
		await expect.poll(() => isDirty(page)).toBe(false);
		const saved = await JSZip.loadAsync(cloud.files.get('mine')!.bytes);
		expect(await saved.file(LAST_SLIDE)!.async('string')).toContain('Many thanks');

		// The next save is an ordinary one, from the combined deck.
		await move(page, 'Product Overview', 55);
		await save(page);
		await expect.poll(() => cloud.writes, { timeout: 30_000 }).toStrictEqual(['mine', 'mine']);
		await expect(combinedNotice(page)).toHaveCount(0);
		const next = await JSZip.loadAsync(cloud.files.get('mine')!.bytes);
		expect(await next.file(LAST_SLIDE)!.async('string')).toContain('Many thanks');
	});

	test('separate changes are combined and shown at the same slide, without a question', async ({
		page,
	}) => {
		const cloud = await openReview(page, { isLive: false });
		await move(page, 'Product Overview', 40);
		await page.evaluate(() => window.__pptxViewer.setActiveSlideIndex(2));
		await changeRemotely(cloud, { [LAST_SLIDE]: thankYou });
		await save(page);
		await expect(combinedNotice(page)).toBeVisible({ timeout: 30_000 });
		expect(await lastSlideText(page)).toContain('Many thanks');
		expect(await leftOf(page, 'Product Overview')).toBe(40);
		await expect.poll(() => page.evaluate(() => window.__pptxViewer.getActiveSlideIndex())).toBe(2);
		await expect.poll(() => isDirty(page)).toBe(false);
		// An undo must not take back what the others wrote.
		expect(await page.evaluate(() => window.__pptxViewer.canUndo())).toBe(false);
	});
});
