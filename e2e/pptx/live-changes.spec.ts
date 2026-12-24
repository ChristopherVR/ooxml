/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * A OneDrive deck that others change while it is open: their changes appear on the slides, around
 * the caret, the selection and the undo steps of this person, whose own edits are stored without
 * File > Save. The same in every binding. Graph is a test-only stand-in.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';

import { saveConflict } from '../docx/save-conflict';
import { slideElements } from './support/deck';
import { pressShortcut } from './support/keyboard';
import type { OneDriveGraphDouble } from './support/onedrive-graph';
import {
	changeRemotely,
	LAST_SLIDE,
	lastSlideText,
	moveTo,
	openReview,
	thankYou,
	TITLE_SLIDE,
} from './support/onedrive-review';

const autosave = (page: Page) => page.getByRole('switch', { name: /AutoSave/u });
const liveNotice = (page: Page) => page.locator('[data-live-notice]');
const isDirty = (page: Page) => page.evaluate(() => window.__pptxViewer.isDirty());
const quarter = (text: string) => (xml: string) => xml.replace('Q2 2026', text);
const titleSlideText = (page: Page) =>
	page.evaluate(() =>
		window.__pptxViewer
			.getSlide(0)!
			.elements.map((element) => ('text' in element ? element.text : ''))
			.join(' | '),
	);
async function storedText(cloud: OneDriveGraphDouble, part: string): Promise<string> {
	const zip = await JSZip.loadAsync(cloud.files.get('mine')!.bytes);
	return zip.file(part)!.async('string');
}
const shapeOf = (page: Page, text: string) =>
	page.evaluate((wanted) => {
		const shape = window.__pptxViewer
			.getSlide(0)!
			.elements.find((element) => 'text' in element && element.text?.trim() === wanted)!;
		return { id: shape.id, x: Math.round(shape.x) };
	}, text);

test.describe('live changes of a OneDrive deck', () => {
	test.setTimeout(120_000);

	test('others write while the caret is in a text box', async ({ page }) => {
		const cloud = await openReview(page);
		await expect(autosave(page)).toBeChecked();

		await slideElements(page).filter({ hasText: 'Product Overview' }).first().dblclick();
		const editor = page.locator('[data-inline-editor]').first();
		await expect(editor).toBeVisible();
		await page.keyboard.press('ControlOrMeta+End');
		await page.keyboard.type(' for');
		await changeRemotely(cloud, { [TITLE_SLIDE]: quarter('Q3 2026'), [LAST_SLIDE]: thankYou });
		// Long enough for the change to arrive; the text box keeps the caret and what is typed.
		await page.waitForTimeout(2_500);
		await expect(editor).toBeVisible();
		await page.keyboard.type(' everyone');
		await expect(editor).toContainText('Product Overview for everyone');
		await page.keyboard.press('Escape');

		await expect.poll(() => lastSlideText(page), { timeout: 30_000 }).toContain('Many thanks');
		await expect.poll(() => cloud.writes.length, { timeout: 30_000 }).toBeGreaterThan(0);
		await expect.poll(() => isDirty(page), { timeout: 30_000 }).toBe(false);
		expect(await titleSlideText(page)).toContain('Product Overview for everyone');
		expect(await titleSlideText(page)).toContain('Q3 2026');
		expect(await page.evaluate(() => window.__pptxViewer.getActiveSlideIndex())).toBe(0);
		await expect(page.getByRole('dialog')).toHaveCount(0);
		const stored = await storedText(cloud, TITLE_SLIDE);
		expect(stored).toContain('for everyone');
		expect(stored).toContain('Q3 2026');
		expect(await storedText(cloud, LAST_SLIDE)).toContain('Many thanks');

		// Undo takes back the own words only, and that is stored too.
		await pressShortcut(page, 'Control+z');
		await expect.poll(() => titleSlideText(page)).not.toContain('for everyone');
		expect(await titleSlideText(page)).toContain('Q3 2026');
		expect(await lastSlideText(page)).toContain('Many thanks');
		await expect
			.poll(() => storedText(cloud, TITLE_SLIDE), { timeout: 30_000 })
			.not.toContain('for everyone');
		expect(await storedText(cloud, TITLE_SLIDE)).toContain('Q3 2026');
	});

	test('a change around the selection leaves it alone and is announced', async ({ page }) => {
		const cloud = await openReview(page);
		const { id } = await shapeOf(page, 'Product Overview');
		await page.evaluate((shape) => window.__pptxViewer.selectElements([shape]), id);
		await changeRemotely(cloud, {
			[TITLE_SLIDE]: (xml) => moveTo('Product Overview', 90)(quarter('Q3 2026')(xml)),
		});
		await expect.poll(() => titleSlideText(page), { timeout: 30_000 }).toContain('Q3 2026');
		expect(await shapeOf(page, 'Product Overview')).toStrictEqual({ id, x: 90 });
		expect(await page.evaluate(() => window.__pptxViewer.getSelectedElementIds())).toStrictEqual([
			id,
		]);
		await expect(slideElements(page).filter({ hasText: 'Q3 2026' }).first()).toBeVisible();
		await expect(page.locator('[data-live-changes]')).toHaveText(
			'The document was updated with changes by others.',
		);
		expect(await isDirty(page)).toBe(false);
		expect(await page.evaluate(() => window.__pptxViewer.canUndo())).toBe(false);
		expect(cloud.writes).toStrictEqual([]);
	});

	test('a locked file keeps the edits here and stores them later', async ({ page }) => {
		const cloud = await openReview(page);
		cloud.failUploads(423);
		const { id } = await shapeOf(page, 'Product Overview');
		await page.evaluate((shape) => window.__pptxViewer.updateElement(shape, { x: 40 }), id);
		await expect(liveNotice(page)).toContainText('The file is in use in another app', {
			timeout: 30_000,
		});
		await expect(page.getByText('Waiting to save', { exact: true }).first()).toBeVisible();
		expect(await isDirty(page)).toBe(true);
		expect(cloud.writes).toStrictEqual([]);
		// What the others store meanwhile still arrives.
		await changeRemotely(cloud, { [LAST_SLIDE]: thankYou });
		await expect.poll(() => lastSlideText(page), { timeout: 30_000 }).toContain('Many thanks');

		cloud.failUploads(0);
		await expect.poll(() => isDirty(page), { timeout: 90_000 }).toBe(false);
		await expect(liveNotice(page)).toHaveCount(0);
		await expect(page.getByRole('dialog')).toHaveCount(0);
		expect(await storedText(cloud, TITLE_SLIDE)).toContain(`<a:off x="${40 * 9525}"`);
		expect(await storedText(cloud, LAST_SLIDE)).toContain('Many thanks');
	});

	test('the same place changed twice waits for File > Save', async ({ page }) => {
		const cloud = await openReview(page);
		const { id } = await shapeOf(page, 'Product Overview');
		await page.evaluate((shape) => window.__pptxViewer.updateElement(shape, { x: 40 }), id);
		await changeRemotely(cloud, { [TITLE_SLIDE]: moveTo('Product Overview', 90) });
		await expect(liveNotice(page)).toContainText('changed the same place', { timeout: 30_000 });
		expect(cloud.writes).toStrictEqual([]);
		await expect(saveConflict(page).dialog).toHaveCount(0);
		await page.getByRole('button', { name: 'Save', exact: true }).first().click();
		await saveConflict(page).chooseAll('mine');
		await expect.poll(() => cloud.writes, { timeout: 30_000 }).toStrictEqual(['mine']);
		await expect(liveNotice(page)).toHaveCount(0);
		await expect.poll(() => isDirty(page)).toBe(false);
		expect((await shapeOf(page, 'Product Overview')).x).toBe(40);
	});

	test('AutoSave switched off neither shows nor stores anything', async ({ page }) => {
		const cloud = await openReview(page);
		await autosave(page).focus();
		await page.keyboard.press('Space');
		await expect(autosave(page)).not.toBeChecked();
		const { id } = await shapeOf(page, 'Product Overview');
		await page.evaluate((shape) => window.__pptxViewer.updateElement(shape, { x: 40 }), id);
		await changeRemotely(cloud, { [LAST_SLIDE]: thankYou });
		await page.waitForTimeout(5_000);
		expect(await lastSlideText(page)).toContain('Thank you');
		expect(cloud.writes).toStrictEqual([]);
		expect(await isDirty(page)).toBe(true);

		await page.keyboard.press('Space');
		await expect(autosave(page)).toBeChecked();
		await expect.poll(() => lastSlideText(page), { timeout: 30_000 }).toContain('Many thanks');
		await expect.poll(() => isDirty(page), { timeout: 30_000 }).toBe(false);
		expect(await storedText(cloud, TITLE_SLIDE)).toContain(`<a:off x="${40 * 9525}"`);
	});
});
