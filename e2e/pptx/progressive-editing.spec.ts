/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright browser test */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { makePptxOpeningDeck, PPTX_OPEN_LARGE } from '../../scripts/perf/perf-budget-pptx.mjs';
import { thumbnail } from './support/deck';
import { armKeyboard } from './support/keyboard';

const CANVAS_ELEMENT = '[data-pptx-viewport] [data-element-id]';
const PROGRESS = '[data-pptx-loading-slides]';

test.describe.configure({ timeout: 90_000 });

/** Wait for the tab's write to commit before destroying the page. No viewer APIs are involved. */
async function waitForEdit(page: Page, fileName: string, text: string): Promise<void> {
	await expect
		.poll(
			() =>
				page.evaluate(
					({ name, edit }) =>
						new Promise<boolean>((resolve) => {
							const key = sessionStorage.getItem('pptx-viewer-session-tab');
							if (!key) return resolve(false);
							const request = indexedDB.open('pptx-viewer-session');
							request.onerror = () => resolve(false);
							request.onsuccess = () => {
								const db = request.result;
								const read = db.transaction('openDeck').objectStore('openDeck').get(key);
								db.close();
								read.onerror = () => resolve(false);
								read.onsuccess = () =>
									resolve(
										read.result?.fileName === name && read.result?.progressive?.includes(edit),
									);
							};
						}),
					{ name: fileName, edit: text },
				),
			{ timeout: 15_000 },
		)
		.toBe(true);
}

/** Leave time to work while slides arrive, also on fast machines. */
async function slowDownArrivals(page: Page): Promise<void> {
	await page.evaluate(() => {
		const idle = window.requestIdleCallback.bind(window);
		window.requestIdleCallback = (callback, options) =>
			idle((time) => {
				if (document.querySelector('[data-pptx-loading-slides]'))
					window.setTimeout(() => callback(time), 150);
				else callback(time);
			}, options);
	});
}

test('refresh during File > Open resumes the picked deck with early edits and all later slides', async ({
	page,
}) => {
	const bytes = await makePptxOpeningDeck(PPTX_OPEN_LARGE);
	await page.goto('/?sample=1');
	await expect(page.getByText(/\b1 of 7\b/u).first()).toBeVisible({ timeout: 45_000 });
	await page
		.getByRole('toolbar', { name: 'Presentation toolbar' })
		.getByRole('tab', { name: 'File', exact: true })
		.click();
	const backstage = page.getByRole('dialog', { name: 'File' });
	await backstage
		.getByRole('button', { name: /^open$/iu })
		.first()
		.click();
	const [picker] = await Promise.all([
		page.waitForEvent('filechooser'),
		backstage
			.getByRole('button', { name: /browse this device/iu })
			.first()
			.click(),
	]);
	// A refresh removes this delay.
	await slowDownArrivals(page);
	await picker.setFiles({
		name: 'picked.pptx',
		mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		buffer: Buffer.from(bytes),
	});
	// Duplicate assigns temporary package ids. A later inline edit must still be recorded.
	await thumbnail(page, 1).first().click({ button: 'right' });
	await page
		.locator('pptx-ui-context-menu')
		.getByRole('menuitem', { name: /^Duplicate/u })
		.click();
	await thumbnail(page, 1).first().click();
	const title = page
		.locator(CANVAS_ELEMENT)
		.getByText('Deck slide 1 shape 1', { exact: true })
		.first();
	await title.dblclick();
	const editor = page.locator('[data-inline-editor]');
	await editor.press('End');
	await editor.press('Z');
	await waitForEdit(page, 'picked.pptx', 'Deck slide 1 shape 1Z');
	await expect(page.locator(PROGRESS)).toBeVisible();
	await page.reload();
	await expect(
		page.locator(CANVAS_ELEMENT).getByText('Deck slide 1 shape 1Z', { exact: true }).first(),
	).toBeVisible({ timeout: 45_000 });
	await expect(page.locator(PROGRESS)).toBeHidden({ timeout: 45_000 });
	await thumbnail(page, 2).first().click();
	await expect(title).toBeVisible();
	await goToSlide(page, PPTX_OPEN_LARGE + 1);
	await expect(
		page
			.locator(CANVAS_ELEMENT)
			.getByText(`Deck slide ${PPTX_OPEN_LARGE} shape 1`, { exact: true })
			.first(),
	).toBeVisible();
});

/** The rail of a long deck draws only the rows in view: scroll to slide `number`'s and click it. */
async function goToSlide(page: Page, number: number): Promise<void> {
	await page
		.locator('[data-pptx-chrome="slide-list"]')
		.first()
		.evaluate(
			(list, share) => {
				list.scrollTop = list.scrollHeight * share;
			},
			(number - 1) / PPTX_OPEN_LARGE,
		);
	await thumbnail(page, number).first().click();
}

test('a long deck is edited while the rest of it parses', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	const bytes = await makePptxOpeningDeck(PPTX_OPEN_LARGE);
	await page.goto('/');
	await page.locator('#file-input').setInputFiles({
		name: 'long.pptx',
		mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		buffer: Buffer.from(bytes),
	});
	const title = page
		.locator(CANVAS_ELEMENT)
		.getByText('Deck slide 1 shape 1', { exact: true })
		.first();
	await expect(title).toBeVisible({ timeout: 45_000 });
	await expect(page.locator(PROGRESS)).toBeVisible();

	await title.dblclick();
	const editor = page.locator('[data-inline-editor]');
	await expect(editor).toBeVisible();
	await editor.press('End');
	await editor.press('Z');
	await editor.blur();
	const edited = page.locator(CANVAS_ELEMENT).getByText('Deck slide 1 shape 1Z', { exact: true });
	await expect(edited.first()).toBeVisible();

	// The rest arrives: the edit is still there, and so is the last slide.
	await expect(page.locator(PROGRESS)).toBeHidden({ timeout: 45_000 });
	await expect(edited.first()).toBeVisible();
	await goToSlide(page, PPTX_OPEN_LARGE);
	await expect(
		page
			.locator(CANVAS_ELEMENT)
			.getByText(`Deck slide ${PPTX_OPEN_LARGE} shape 1`, { exact: true })
			.first(),
	).toBeVisible();

	// Undo takes back the edit alone.
	await goToSlide(page, 1);
	await page.keyboard.press('Control+z');
	await expect(title).toBeVisible();
	expect(errors).toEqual([]);
});

test('Find follows the slides that arrive, and Replace All waits for the whole deck', async ({
	page,
}) => {
	const bytes = await makePptxOpeningDeck(PPTX_OPEN_LARGE);
	await page.goto('/');
	await slowDownArrivals(page);
	await page.locator('#file-input').setInputFiles({
		name: 'long.pptx',
		mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		buffer: Buffer.from(bytes),
	});
	const shape = (slide: number, text: string) =>
		page.locator(CANVAS_ELEMENT).getByText(`Deck slide ${slide} ${text}`, { exact: true }).first();
	await expect(shape(1, 'shape 12')).toBeVisible({ timeout: 45_000 });
	await expect(page.locator(PROGRESS)).toBeVisible();

	await armKeyboard(page);
	await page.keyboard.press('Control+h');
	// One match a slide.
	await page.locator('input[placeholder*="Find" i]').first().fill('shape 12');
	await page.locator('input[placeholder*="Replace with" i]').first().fill('last one');
	await expect(page.getByText('Slides are still loading. More matches may follow.')).toBeVisible();
	const status = (total: string) =>
		page
			.getByText(new RegExp(`^\\s*1\\s+(?:of|/)\\s+${total}\\s*$`, 'u'))
			.filter({ visible: true });
	const count = async () =>
		Number(/(\d+)\s*$/u.exec((await status('\\d+').first().textContent())?.trim() ?? '')?.[1]);
	const early = await count();
	expect(early).toBeLessThan(PPTX_OPEN_LARGE);
	await expect.poll(count).toBeGreaterThan(early);

	// It waits, can be taken back, and waits again.
	const replaceAll = page.getByRole('button', { name: /^Replace All(?: matches)?$/iu });
	const cancel = page.getByRole('button', { name: 'Cancel Replace All' });
	await replaceAll.click();
	await expect(shape(1, 'shape 12')).toBeVisible();
	await cancel.click();
	await replaceAll.click();
	await expect(cancel).toBeVisible();

	await expect(page.locator(PROGRESS)).toBeHidden({ timeout: 60_000 });
	await expect(shape(1, 'last one')).toBeVisible();
	await expect(cancel).toHaveCount(0);
	await page.keyboard.press('Escape');
	await goToSlide(page, PPTX_OPEN_LARGE);
	await expect(shape(PPTX_OPEN_LARGE, 'last one')).toBeVisible();

	// One undo step for the whole deck, which shows the slide that Replace All was asked on.
	await page.keyboard.press('Control+z');
	await expect(shape(1, 'shape 12')).toBeVisible();
	await goToSlide(page, PPTX_OPEN_LARGE);
	await expect(shape(PPTX_OPEN_LARGE, 'shape 12')).toBeVisible();
	await expect(shape(PPTX_OPEN_LARGE, 'last one')).toHaveCount(0);
});

test('an edited deck whose last slide is damaged stays open and is offered as a copy', async ({
	page,
}) => {
	const { default: JSZip } = await import('jszip');
	const zip = await JSZip.loadAsync(await makePptxOpeningDeck(PPTX_OPEN_LARGE));
	zip.file(`ppt/slides/slide${PPTX_OPEN_LARGE}.xml`, '<p:sld');
	await page.goto('/');
	await page.locator('#file-input').setInputFiles({
		name: 'damaged.pptx',
		mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		buffer: await zip.generateAsync({ type: 'nodebuffer' }),
	});
	const title = page
		.locator(CANVAS_ELEMENT)
		.getByText('Deck slide 1 shape 1', { exact: true })
		.first();
	await expect(title).toBeVisible({ timeout: 45_000 });
	await title.dblclick();
	const editor = page.locator('[data-inline-editor]');
	await expect(editor).toBeVisible();
	await editor.press('End');
	await editor.press('Z');

	const notice = page.locator('[data-pptx-deck-incomplete]');
	await expect(notice).toBeVisible({ timeout: 45_000 });
	// The failure does not end the edit. Only React edits inside the element, so leave it first.
	await expect(editor).toHaveText('Deck slide 1 shape 1Z');
	await editor.blur();
	const edited = page
		.locator(CANVAS_ELEMENT)
		.getByText('Deck slide 1 shape 1Z', { exact: true })
		.first();
	await expect(edited).toBeVisible();
	await edited.dblclick();
	await editor.press('End');
	await editor.press('X');
	await editor.blur();
	await waitForEdit(page, 'damaged.pptx', 'Deck slide 1 shape 1ZX');
	await page.reload();
	await expect(notice).toBeVisible({ timeout: 45_000 });
	await expect(
		page.locator(CANVAS_ELEMENT).getByText('Deck slide 1 shape 1ZX', { exact: true }).first(),
	).toBeVisible();
	const download = page.waitForEvent('download');
	await notice.getByRole('button').click();
	expect((await download).suggestedFilename()).toBe('damaged-incomplete.pptx');
	await expect(notice.getByRole('status')).toContainText('damaged-incomplete.pptx');

	// File > New leaves the incomplete deck behind.
	await page
		.getByRole('toolbar', { name: 'Presentation toolbar' })
		.getByRole('tab', { name: 'File', exact: true })
		.click();
	await page
		.getByRole('dialog', { name: 'File' })
		.getByRole('button', { name: /Blank Presentation/u })
		.first()
		.click();
	await page.getByRole('alertdialog').getByRole('button', { name: 'Discard' }).click();
	await expect(notice).toHaveCount(0);
	await expect(title).toHaveCount(0);
});
