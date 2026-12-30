import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

import { savePptxViaBackstage } from './save-pptx';
import { fixture, loadDeck, ribbonTab, selectElement, slideStage } from './support/deck';
import { readFixtureLayout } from './support/fixture-layout';
import { pressShortcut } from './support/keyboard';

test.use({ viewport: { width: 1600, height: 950 } });

test('undo and redo a saved chart paste on an empty layout', async ({ page }) => {
	const path = fixture('chart-data-fidelity.pptx');
	const layout = await readFixtureLayout(path);
	await loadDeck(page, path);
	const chart = await page.evaluate(() => {
		const api = window.__pptxViewer;
		return api.getElements(api.getActiveSlideIndex()).find(({ type }) => type === 'chart')!.id;
	});
	const stage = slideStage(page);
	await selectElement(page, stage.locator(`[data-element-id="${chart}"]`).first());
	await pressShortcut(page, 'ControlOrMeta+c');
	await ribbonTab(page, 'View').click();
	await page.getByRole('button', { name: 'Templates Off' }).click();
	await expect(page.getByRole('button', { name: 'Templates On' })).toBeVisible();
	await pressShortcut(page, 'ControlOrMeta+v');
	const pasted = stage.locator('[data-element-id^="layout-"]');
	await expect(pasted.first()).toBeVisible();

	const savedCharts = async () => {
		const download = await savePptxViaBackstage(page);
		const zip = await JSZip.loadAsync(await readFile(await download.path()));
		const xml = await zip.file(layout.path)!.async('string');
		return xml.match(/<c:chart\b/gu) ?? [];
	};
	expect(await savedCharts()).toHaveLength(1);
	await page.getByRole('button', { name: /^Undo/u }).filter({ visible: true }).first().click();
	await expect(pasted).toHaveCount(0);
	expect(await savedCharts()).toHaveLength(0);
	await page.getByRole('button', { name: /^Redo/u }).filter({ visible: true }).first().click();
	await expect(pasted.first()).toBeVisible();
	expect(await savedCharts()).toHaveLength(1);
});
