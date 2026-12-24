/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Somebody else saves the OneDrive deck that is open in the viewer. Separate changes are combined and
 * shown at the same slide; both moving one shape opens the conflict dialog, and nothing is written
 * before the user chose. The same in every binding. Graph is a test-only stand-in.
 */
import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import type { PowerPointViewerAPI } from 'pptx-viewer-shared';

import { combinedNotice, saveConflict } from '../docx/save-conflict';
import { loadDeck } from './support/deck';
import { ONEDRIVE_TEST_TOKEN, routeOneDriveGraph } from './support/onedrive-graph';
import type { OneDriveGraphDouble } from './support/onedrive-graph';

declare global {
	interface Window {
		/** Public component handle exposed by each development demo. */
		__pptxViewer: PowerPointViewerAPI;
	}
}

const EMU = 9525;
const TITLE_SLIDE = 'ppt/slides/slide1.xml';
const LAST_SLIDE = 'ppt/slides/slide7.xml';

async function changeRemotely(
	cloud: OneDriveGraphDouble,
	changes: Record<string, (xml: string) => string>,
) {
	const file = cloud.files.get('mine')!;
	const zip = await JSZip.loadAsync(file.bytes);
	for (const [part, change] of Object.entries(changes)) {
		const before = await zip.file(part)!.async('string');
		const after = change(before);
		expect(after).not.toBe(before);
		zip.file(part, after);
	}
	file.bytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
	file.revision += 1;
}
const thankYou = (xml: string) => xml.replace('Thank you', 'Many thanks');
/** Moves the shape with `text` so that its left edge is at `x` pixels. */
const moveTo = (text: string, x: number) => (xml: string) =>
	xml.replace(/<p:sp>.*?<\/p:sp>/gsu, (shape) =>
		shape.includes(`>${text}<`) ? shape.replace(/<a:off x="\d+"/u, `<a:off x="${x * EMU}"`) : shape,
	);

async function openReview(page: Page): Promise<OneDriveGraphDouble> {
	const cloud = await routeOneDriveGraph(page, {
		mine: {
			name: 'Quarterly review.pptx',
			bytes: await readFile(new URL('./fixtures/sample-deck.pptx', import.meta.url)),
		},
	});
	await loadDeck(page);
	await page
		.getByRole('toolbar', { name: 'Presentation toolbar' })
		.getByRole('tab', { name: 'File', exact: true })
		.click();
	const backstage = page.getByRole('dialog', { name: 'File' });
	await backstage.locator('[data-pptx-backstage-nav-item]', { hasText: /^\s*Open\s*$/u }).click();
	await backstage.getByRole('tab', { name: 'OneDrive', exact: true }).click();
	await backstage.getByRole('button', { name: 'Sign in', exact: true }).click();
	const signIn = page.getByRole('dialog', { name: 'Connect OneDrive (demo)' });
	await signIn.getByLabel('Access token').fill(ONEDRIVE_TEST_TOKEN);
	await signIn.getByRole('button', { name: 'Continue', exact: true }).click();
	await backstage.getByRole('option', { name: /Quarterly review/iu }).click();
	await expect(backstage).toBeHidden({ timeout: 30_000 });
	await expect
		.poll(() => page.evaluate(() => window.__pptxViewer?.getSlideCount()), { timeout: 30_000 })
		.toBe(7);
	return cloud;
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
const lastSlideText = (page: Page) =>
	page.evaluate(() =>
		window.__pptxViewer
			.getSlide(6)!
			.elements.map((element) => ('text' in element ? element.text : ''))
			.join(' '),
	);

test.describe('saving a OneDrive deck that others changed too', () => {
	test('a version is chosen for a shape both moved, and the viewer shows the result', async ({
		page,
	}) => {
		const cloud = await openReview(page);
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
		const cloud = await openReview(page);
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
