/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright API */
import { readFile } from 'node:fs/promises';
import { basename } from 'node:path';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';

import { zoomInButton, zoomOutButton, stageWidth } from './support/chrome';
import { loadDeck, openRibbonTab, SAMPLE_DECK, slideStage, zoomFitButton } from './support/deck';

test.use({ viewport: { width: 1440, height: 900 } });

const bar = (page: Page) => page.locator('pptx-ui-status-bar');

test('the shared status bar exposes the counter, save state and named controls', async ({
	page,
}, info) => {
	await loadDeck(page);
	await slideStage(page).waitFor();
	await expect(bar(page)).toHaveCount(1);
	await page.screenshot({ path: info.outputPath('status-bar.png') });
	await expect(bar(page).getByText(/^Slide 1 of \d+$/u)).toBeVisible();
	await expect(bar(page).getByText(/saved|unsaved/iu)).toBeVisible();
	for (const name of ['Normal view', 'Slide sorter', 'Slide show', 'Zoom out', 'Zoom in']) {
		await expect(bar(page).getByRole('button', { name, exact: true })).toBeVisible();
	}
	await expect(bar(page).getByRole('button', { name: /^\d+%, Zoom to fit$/u })).toHaveText(
		/^\d+%$/u,
	);
	// Normal is the active view on load; the bar is not a landmark.
	await expect(bar(page).getByRole('button', { name: 'Normal view', exact: true })).toHaveAttribute(
		'aria-pressed',
		'true',
	);
	await expect(bar(page).getByRole('toolbar')).toHaveCount(0);
});

test('zoom controls resize the stage and zoom-to-fit restores it', async ({ page }) => {
	await loadDeck(page);
	await slideStage(page).waitFor();
	const fitted = await stageWidth(page);
	await zoomInButton(page).click();
	await expect.poll(() => stageWidth(page)).toBeGreaterThan(fitted);
	await zoomOutButton(page).click();
	await zoomFitButton(page).click();
	await expect.poll(() => stageWidth(page)).toBeCloseTo(fitted, -1);
});

test('keyboard activation of the notes toggle reflects pressed state', async ({ page }) => {
	await loadDeck(page);
	await slideStage(page).waitFor();
	const notes = bar(page).getByRole('button', { name: 'Toggle notes', exact: true });
	const before = await notes.getAttribute('aria-pressed');
	await notes.focus();
	await expect(notes).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(notes).not.toHaveAttribute('aria-pressed', before ?? 'false');
	await page.keyboard.press('Space');
	await expect(notes).toHaveAttribute('aria-pressed', before ?? 'false');
});

test('the slide sorter opens from the status bar with the keyboard', async ({ page }) => {
	await loadDeck(page);
	await slideStage(page).waitFor();
	const sorter = bar(page).getByRole('button', { name: 'Slide sorter', exact: true });
	await sorter.focus();
	await page.keyboard.press('Enter');
	await expect(page.getByRole('heading', { name: /slide sorter/iu }).first()).toBeVisible();
});

test('the statusBar panel customization removes the shared element', async ({ page }) => {
	const customization = { hiddenPanels: ['statusBar'] };
	await loadDeck(
		page,
		undefined,
		`/?customization=${encodeURIComponent(JSON.stringify(customization))}`,
	);
	await slideStage(page).waitFor();
	await expect(bar(page)).toHaveCount(0);
});

test.describe('touch status bar', () => {
	test.use({ hasTouch: true });
	test('targets, theme tokens, focus and forced colors remain usable', async ({ page }) => {
		await loadDeck(page);
		await slideStage(page).waitFor();
		await page.setViewportSize({ width: 900, height: 900 });
		await bar(page).evaluate((host) => host.style.setProperty('--pptx-primary', '#123456'));
		const normal = bar(page).getByRole('button', { name: 'Normal view', exact: true });
		const box = await normal.boundingBox();
		expect(box!.height).toBeGreaterThanOrEqual(44);
		expect(box!.width).toBeGreaterThanOrEqual(44);
		// Pressed state takes its colour from the inherited theme token.
		await expect(normal).toHaveCSS('color', 'rgb(18, 52, 86)');
		await normal.focus();
		await expect(normal).toBeFocused();
		await page.emulateMedia({ forcedColors: 'active' });
		await expect(normal).toBeVisible();
	});
});

async function readRecoveryBytes(page: Page, fileName: string): Promise<number[] | null> {
	return page.evaluate(async (name) => {
		const dbName = 'pptx-viewer-autosave';
		// An early probe must not create an empty version 1 database before AutoRecover.
		if (!(await indexedDB.databases()).some(({ name }) => name === dbName)) return null;
		return new Promise<number[] | null>((resolve, reject) => {
			const open = indexedDB.open(dbName);
			open.onerror = () => reject(open.error);
			open.onsuccess = () => {
				const db = open.result;
				if (!db.objectStoreNames.contains('recoveryVersions')) {
					db.close();
					resolve(null);
					return;
				}
				const read = db
					.transaction('recoveryVersions', 'readonly')
					.objectStore('recoveryVersions')
					.get(name);
				read.onerror = () => {
					db.close();
					reject(read.error);
				};
				read.onsuccess = () => {
					db.close();
					const bytes: unknown = read.result?.data;
					if (bytes instanceof ArrayBuffer) resolve(Array.from(new Uint8Array(bytes)));
					else resolve(bytes instanceof Uint8Array ? Array.from(bytes) : null);
				};
			};
		});
	}, fileName);
}

async function slideCount(bytes: Uint8Array): Promise<number> {
	const file = await (await JSZip.loadAsync(bytes)).file('ppt/presentation.xml')?.async('string');
	if (!file) throw new Error('Recovery snapshot was missing the presentation part.');
	return [...file.matchAll(/<p:sldId(?=[\s/>])/gu)].length;
}

test('AutoRecover captures an added slide without marking the document as saved', async ({
	page,
}) => {
	await loadDeck(page);
	await slideStage(page).waitFor();
	const save = bar(page).locator('[data-item="save"]');
	const fileName = basename(SAMPLE_DECK);
	const originalCount = await slideCount(await readFile(SAMPLE_DECK));
	expect(originalCount).toBeGreaterThan(0);
	await expect(save).toHaveText('All saved');
	expect(await readRecoveryBytes(page, fileName)).toBeNull();

	await openRibbonTab(page, 'Home');
	await page
		.getByRole('button', { name: /new slide/iu })
		.first()
		.click();

	// Check the recovered presentation's actual slide IDs. A timer or a status
	// label alone cannot prove that the edited deck made it into recovery storage.
	await expect
		.poll(
			async () => {
				const bytes = await readRecoveryBytes(page, fileName);
				return bytes ? slideCount(Uint8Array.from(bytes)) : null;
			},
			{ timeout: 30_000 },
		)
		.toBe(originalCount + 1);
	await expect(save).toHaveText('Unsaved changes');
});
