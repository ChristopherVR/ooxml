/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * View > Color/Grayscale: Color, Grayscale and Black and White for the editing view. A viewer
 * preference like View Gridlines: the print filter on the slide and the thumbnails, no undo step,
 * nothing in the deck. Some bindings (Svelte, vanilla) present inside the editing viewport, so the
 * slide show and every ancestor of it must stay unfiltered. Run on all five bindings.
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { loadDeck, ribbon, selectElement, slideElements, slideStage } from './support/deck';
import {
	downloadBytes,
	downloadViaCard,
	openBackstageExport,
	PDF_CARD,
	pdfImageXObjectCount,
	PNG_CARD,
} from './support/exports';
import { selectRibbonTab } from './support/render-ready';
import { SHOW_STAGE, startPresenting } from './support/show';

test.use({ viewport: { width: 1440, height: 900 } });

const control = (page: Page, id: string): Locator =>
	ribbon(page).locator(`[data-ribbon-control="${id}"] button`).first();

/** The filter a thing is shown with: its own or that of the nearest element around it. */
const filterOf = (target: Locator): Promise<string> =>
	target.evaluate((start) => {
		for (let node: Element | null = start; node; node = node.parentElement) {
			const { filter } = getComputedStyle(node);
			if (filter !== 'none') return filter;
		}
		return 'none';
	});

async function openView(page: Page): Promise<void> {
	await loadDeck(page);
	await selectRibbonTab(page, 'View');
}

test('View > Color/Grayscale offers the three modes, Color pressed by default', async ({
	page,
}) => {
	await openView(page);
	await expect(control(page, 'view.colorGrayscale.color')).toHaveAttribute('aria-pressed', 'true');
	await expect(control(page, 'view.colorGrayscale.grayscale')).toHaveAttribute(
		'aria-pressed',
		'false',
	);
	await expect(control(page, 'view.colorGrayscale.blackAndWhite')).toHaveAttribute(
		'aria-pressed',
		'false',
	);
});

test('Grayscale and Black and White filter the slide and thumbnails, with no undo step', async ({
	page,
}) => {
	await openView(page);
	const undo = page.getByRole('button', { name: 'Undo', exact: true }).first();
	const undoWasDisabled = await undo.isDisabled();
	const thumbnails = page.locator('[data-pptx-chrome="slide-list"]').first();
	expect(await filterOf(slideStage(page))).toBe('none');

	await control(page, 'view.colorGrayscale.grayscale').click();
	await expect.poll(() => filterOf(slideStage(page))).toContain('grayscale(1)');
	expect(await filterOf(thumbnails)).toContain('grayscale(1)');
	await expect(control(page, 'view.colorGrayscale.grayscale')).toHaveAttribute(
		'aria-pressed',
		'true',
	);
	await expect(control(page, 'view.colorGrayscale.color')).toHaveAttribute('aria-pressed', 'false');
	await expect(page.locator('[data-pptx-color-view="grayscale"]')).toHaveCount(1);

	await control(page, 'view.colorGrayscale.blackAndWhite').click();
	await expect.poll(() => filterOf(slideStage(page))).toContain('contrast(2)');
	expect(await filterOf(slideStage(page))).toContain('grayscale(1)');

	await control(page, 'view.colorGrayscale.color').click();
	await expect.poll(() => filterOf(slideStage(page))).toBe('none');
	await expect(page.locator('[data-pptx-color-view]')).toHaveCount(0);
	expect(await undo.isDisabled()).toBe(undoWasDisabled);
});

test('the filter leaves selection handles on their element', async ({ page }) => {
	await openView(page);
	await selectElement(page, slideElements(page).first());
	const handle = page.locator('[data-pptx-handle-kind]').first();
	await expect(handle).toBeVisible();
	const offset = async () => {
		const [element, grip] = await Promise.all([
			slideElements(page).first().boundingBox(),
			handle.boundingBox(),
		]);
		return { x: (grip?.x ?? 0) - (element?.x ?? 0), y: (grip?.y ?? 0) - (element?.y ?? 0) };
	};
	const before = await offset();
	await control(page, 'view.colorGrayscale.grayscale').click();
	await expect.poll(() => filterOf(slideStage(page))).toContain('grayscale(1)');
	const after = await offset();
	expect(Math.abs(after.x - before.x)).toBeLessThan(2);
	expect(Math.abs(after.y - before.y)).toBeLessThan(2);
});

test('an exported slide keeps its colours while the view is grayscale', async ({ page }) => {
	await openView(page);
	await control(page, 'view.colorGrayscale.grayscale').click();
	await expect.poll(() => filterOf(slideStage(page))).toContain('grayscale(1)');
	await openBackstageExport(page);
	const png = await downloadBytes(await downloadViaCard(page, PNG_CARD));
	const colored = await page.evaluate(async (base64) => {
		const bytes = Uint8Array.from(atob(base64), (char) => char.charCodeAt(0));
		const bitmap = await createImageBitmap(new Blob([bytes], { type: 'image/png' }));
		const canvas = new OffscreenCanvas(320, 180);
		const context = canvas.getContext('2d')!;
		context.drawImage(bitmap, 0, 0, 320, 180);
		const { data } = context.getImageData(0, 0, 320, 180);
		let count = 0;
		for (let i = 0; i < data.length; i += 4) {
			const rgb = [data[i]!, data[i + 1]!, data[i + 2]!];
			if (Math.max(...rgb) - Math.min(...rgb) > 40) count++;
		}
		return count;
	}, Buffer.from(png).toString('base64'));
	expect(colored).toBeGreaterThan(50);
});

test('a PDF keeps its pages as text and shapes while the view is grayscale', async ({ page }) => {
	await openView(page);
	await openBackstageExport(page);
	const color = await downloadBytes(await downloadViaCard(page, PDF_CARD));
	await page.keyboard.press('Escape');
	await selectRibbonTab(page, 'View');
	await control(page, 'view.colorGrayscale.grayscale').click();
	await expect.poll(() => filterOf(slideStage(page))).toContain('grayscale(1)');
	await openBackstageExport(page);
	const gray = await downloadBytes(await downloadViaCard(page, PDF_CARD));
	expect(pdfImageXObjectCount(gray)).toBe(pdfImageXObjectCount(color));
});

test('Grayscale never reaches the slide show (or any ancestor of it)', async ({ page }) => {
	await openView(page);
	await control(page, 'view.colorGrayscale.blackAndWhite').click();
	await expect.poll(() => filterOf(slideStage(page))).toContain('contrast(2)');
	await startPresenting(page);
	const filters = await page
		.locator(SHOW_STAGE)
		.first()
		.evaluate((stage) => {
			const found: string[] = [];
			for (let node: Element | null = stage; node; node = node.parentElement) {
				found.push(getComputedStyle(node).filter);
			}
			return found;
		});
	expect(filters.filter((value) => value !== 'none')).toEqual([]);
});
