/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright API */
import { writeFile } from 'node:fs/promises';

import { expect, test, type Locator, type Page } from '@playwright/test';
import JSZip from 'jszip';

import { savePptxViaBackstage } from './save-pptx';
import { elementWithText, fixture, loadDeck, selectElement, slideStage } from './support/deck';
import { downloadBytes } from './support/exports';

test.use({ viewport: { width: 1440, height: 900 } });

/** The download of PowerPoint's built-in layouts, which a layout switch needs. */
const LIBRARY = /smartart-layouts-[^/]*\.js/u;
/** The layout of the deck's diagram before anything is done to it. */
const ORIGINAL_LAYOUT = 'urn:pptx-viewer/layout/list';

/** Holds the library's download from now on until it is let through. */
async function holdLibrary(page: Page): Promise<() => void> {
	let release = () => {};
	const held = new Promise<void>((resolve) => (release = resolve));
	await page.route(LIBRARY, async (route) => {
		await held;
		await route.continue();
	});
	return release;
}

const layoutButton = (page: Page, family: string): Locator =>
	page.getByTestId(`smartart-layout-${family}`).first();
const progress = (page: Page) => page.locator('[data-pptx-command-progress]');
const lines = (page: Page) =>
	page.locator('pptx-ui-smartart-text-pane').locator('input[data-node]');

async function openDiagram(page: Page): Promise<void> {
	await loadDeck(page, fixture('smartart-build-reveal.pptx'));
	await selectElement(page, elementWithText(page, 'Alpha'));
	await expect(layoutButton(page, 'cycle')).toBeVisible();
}

/** The saved deck's layout definition ids, node texts and shape count. */
async function savedDiagram(page: Page, path?: string) {
	const bytes = await downloadBytes(await savePptxViaBackstage(page));
	if (path) await writeFile(path, bytes);
	const zip = await JSZip.loadAsync(bytes);
	const part = (name: string) => zip.file(`ppt/diagrams/${name}1.xml`)!.async('string');
	const [layout, data, drawing] = await Promise.all([
		part('layout'),
		part('data'),
		part('drawing'),
	]);
	return {
		layout: /uniqueId="([^"]*)"/u.exec(layout)?.[1],
		texts: [...data.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((match) => match[1]),
		shapes: [...drawing.matchAll(/<dsp:sp modelId="([^"]*)"/gu)].map((match) => match[1]),
	};
}

test('a layout switch waits for the layouts, keeps the last pick and the edits made meanwhile', async ({
	page,
}, info) => {
	const release = await holdLibrary(page);
	await openDiagram(page);
	await layoutButton(page, 'process').click();
	await expect(progress(page)).toHaveText(/\S/u);
	await layoutButton(page, 'cycle').click();
	await expect(progress(page)).toHaveCount(1);
	await page.screenshot({ path: info.outputPath('waiting.png') });

	await lines(page).first().fill('Edited while waiting');
	await lines(page).first().blur();
	await expect(slideStage(page)).toContainText('Edited while waiting');
	await expect(layoutButton(page, 'cycle')).toHaveAttribute('aria-pressed', 'false');

	release();
	await expect(progress(page)).toHaveCount(0);
	await expect(layoutButton(page, 'cycle')).toHaveAttribute('aria-pressed', 'true');
	await expect(slideStage(page)).toContainText('Edited while waiting');
	await page.screenshot({ path: info.outputPath('switched.png') });

	const path = info.outputPath('switched.pptx');
	const saved = await savedDiagram(page, path);
	expect(saved.layout).toMatch(/^urn:microsoft\.com\/office\/officeart\//u);
	expect(saved.layout).toMatch(/cycle/iu);
	expect(saved.texts).toEqual(expect.arrayContaining(['Edited while waiting', 'Beta', 'Gamma']));
	expect(new Set(saved.shapes).size).toBe(saved.shapes.length);

	await loadDeck(page, path);
	await expect(slideStage(page)).toContainText('Edited while waiting');
});

test('one Undo takes a finished layout switch back and no more', async ({ page }) => {
	const release = await holdLibrary(page);
	await openDiagram(page);
	await layoutButton(page, 'cycle').click();
	await expect(progress(page)).toHaveCount(1);
	await lines(page).first().fill('Kept text');
	await lines(page).first().blur();
	release();
	await expect(layoutButton(page, 'cycle')).toHaveAttribute('aria-pressed', 'true');
	await page.locator('[data-pptx-viewport]').first().focus();
	await page.keyboard.press('Control+z');
	await expect(slideStage(page)).toContainText('Kept text');
	// Undo may leave nothing selected, and the inspector shows the layout of a selected diagram.
	await selectElement(page, elementWithText(page, 'Kept text'));
	await expect(layoutButton(page, 'cycle')).toHaveAttribute('aria-pressed', 'false');
});

for (const [name, leave] of [
	['deleting the diagram', async (page: Page) => page.keyboard.press('Delete')],
	['changing the slide', async (page: Page) => page.keyboard.press('Control+m')],
	['Undo', async (page: Page) => page.keyboard.press('Control+z')],
] as const) {
	test(`${name} takes a waiting layout switch back`, async ({ page }) => {
		const release = await holdLibrary(page);
		await openDiagram(page);
		await layoutButton(page, 'cycle').click();
		await expect(progress(page)).toHaveCount(1);
		await selectElement(page, elementWithText(page, 'Alpha'));
		await leave(page);
		await expect(progress(page)).toHaveCount(0);
		const loaded = page.waitForResponse(LIBRARY);
		release();
		await loaded;
		if (name === 'deleting the diagram') {
			await expect(slideStage(page)).not.toContainText('Alpha');
			return;
		}
		expect((await savedDiagram(page)).layout).toBe(ORIGINAL_LAYOUT);
	});
}

test('a failed download says so and leaves the diagram as it was', async ({ page }) => {
	await page.route(LIBRARY, (route) => route.abort());
	await openDiagram(page);
	const before = await savedDiagram(page);
	await selectElement(page, elementWithText(page, 'Alpha'));
	await layoutButton(page, 'cycle').click();
	const dialog = page.getByRole('alertdialog').filter({ hasText: /could not be loaded/iu });
	await expect(dialog).toBeVisible();
	await expect(progress(page)).toHaveCount(0);
	await dialog.getByRole('button', { name: 'Cancel' }).click();
	await expect(dialog).toHaveCount(0);
	expect(await savedDiagram(page)).toEqual(before);
});
