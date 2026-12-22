/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright browser test */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { makePptxOpeningDeck, PPTX_OPEN_LARGE } from '../../scripts/perf/perf-budget-pptx.mjs';
import { thumbnail } from './support/deck';

const CANVAS_ELEMENT = '[data-pptx-viewport] [data-element-id]';
const PROGRESS = '[data-pptx-loading-slides]';

test.describe.configure({ timeout: 90_000 });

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
	await expect(
		page.locator(CANVAS_ELEMENT).getByText('Deck slide 1 shape 1Z', { exact: true }).first(),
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
