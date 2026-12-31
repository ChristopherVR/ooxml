/**
 * A long presentation in the suite: its first slides are edited while the rest loads, the edit is
 * saved with the whole deck, and one whose load fails after an edit stays open without ever
 * reaching the library.
 *
 * Run against a served build: bun run build:suite, bun run preview:suite, then
 * SUITE_URL=http://localhost:8123 node scripts/suite/suite-pptx-long-open-check.mjs
 */
import { createRequire } from 'node:module';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { makePptxOpeningDeck, PPTX_OPEN_LARGE } from '../perf/perf-budget-pptx.mjs';
import { fileCommand, ribbonLayoutInit } from './suite-check-init.mjs';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const browser = await chromium.launch();
try {
	const page = await browser.newPage({ viewport: { width: 1440, height: 960 } });
	await page.addInitScript(ribbonLayoutInit);
	page.setDefaultTimeout(45000);
	const errors = [];
	page.on('pageerror', (error) => errors.push(error.message));
	// Leaving with unsaved changes asks; the check says yes.
	page.on('dialog', (dialog) => dialog.accept());
	const home = process.env.SUITE_URL || 'http://127.0.0.1:8123';
	await page.goto(home);

	const tab = (name) => page.locator('#tabs [role=tab][data-open]').filter({ hasText: name });
	const text = (value) =>
		page
			.locator('[data-pptx-viewport] [data-element-id]')
			.getByText(value, { exact: true })
			.filter({ visible: true })
			.first();
	const progress = page.locator('[data-pptx-loading-slides]').filter({ visible: true });
	const incomplete = page.locator('[data-pptx-deck-incomplete]');
	const open = (name, bytes) =>
		page.locator('#file-input').setInputFiles({
			name,
			mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
			buffer: Buffer.from(bytes),
		});
	const typeInTitle = async () => {
		await text('Deck slide 1 shape 1').dblclick();
		const editor = page.locator('[data-inline-editor]').filter({ visible: true });
		await editor.press('End');
		await editor.press('Z');
		await editor.blur();
		await expect(text('Deck slide 1 shape 1Z')).toBeVisible();
	};

	const deck = await makePptxOpeningDeck(PPTX_OPEN_LARGE);
	await open('long.pptx', deck);
	await expect(text('Deck slide 1 shape 1')).toBeVisible();
	await expect(progress).toBeVisible();
	await expect(page.locator('.document-loading')).toHaveCount(0);
	await typeInTitle();
	await expect(tab('long.pptx')).toContainText('•');
	// Save is asked for before the last slide is there, and still writes all of them.
	await fileCommand(page, 'save');
	await expect(page.locator('#save-state')).toContainText('Saved to this device');
	await expect(progress).toHaveCount(0);
	await expect(tab('long.pptx')).not.toContainText('•');
	await page.goto(home);
	await page.locator('#files').getByText('long.pptx').first().click();
	await expect(text('Deck slide 1 shape 1Z')).toBeVisible();
	// A deck cut short would lack its last slide, and say so.
	await expect(progress).toHaveCount(0);
	await expect(incomplete).toHaveCount(0);

	const zip = await JSZip.loadAsync(deck);
	zip.file(`ppt/slides/slide${PPTX_OPEN_LARGE}.xml`, '<p:sld');
	await open('damaged.pptx', await zip.generateAsync({ type: 'nodebuffer' }));
	await expect(text('Deck slide 1 shape 1')).toBeVisible();
	await typeInTitle();
	await expect(incomplete).toBeVisible();
	await expect(text('Deck slide 1 shape 1Z')).toBeVisible();
	await expect(tab('damaged.pptx')).toContainText('•');
	await fileCommand(page, 'save');
	await expect(page.locator('#workspace-errors')).toContainText('did not finish loading');
	await expect(tab('damaged.pptx')).toContainText('•');

	// The bar says what a reload costs, and leaving asks even when Settings turned the question off.
	await expect(page.locator('#save-state')).toHaveText(/closing or reloading loses these edits/);
	const asksBeforeLeaving = await page.evaluate(() => {
		const key = 'ooxml-suite-settings';
		const newValue = JSON.stringify({
			...JSON.parse(localStorage.getItem(key) ?? '{}'),
			confirmClose: false,
		});
		window.dispatchEvent(new StorageEvent('storage', { key, newValue }));
		return !window.dispatchEvent(new Event('beforeunload', { cancelable: true }));
	});
	assert.equal(asksBeforeLeaving, true);

	const dialog = page.locator('#dialog');
	// Another workspace is no way out: saving cannot work, closing the presentation can.
	await page.locator('#profile-toggle').click();
	await page.locator('[data-workspace-switch]').click();
	await page.locator('[data-profile-add]').click();
	await dialog.getByLabel('Profile name').fill('Second');
	await dialog.getByRole('button', { name: 'Create profile' }).click();
	await expect(dialog.getByRole('alert')).toContainText(
		'damaged.pptx did not finish loading, so it cannot be saved. Close that presentation',
	);
	await page.locator('#dialog-close').click();

	const close = page.getByRole('button', { name: 'Close damaged.pptx' });
	await close.click();
	await dialog.getByRole('button', { name: 'Go back' }).click();
	await expect(text('Deck slide 1 shape 1Z')).toBeVisible();
	await close.click();
	await dialog.getByRole('button', { name: 'Close without saving' }).click();
	await expect(tab('damaged.pptx')).toHaveCount(0);

	// The library still has the file as it came, not the slides that had loaded.
	await page.goto(home);
	await page.locator('#files').getByText('damaged.pptx').first().click();
	await expect(text('Deck slide 1 shape 1')).toBeVisible();

	assert.deepEqual(errors, []);
	console.log('Long presentation: edited while it loads, saved whole, never saved in part.');
} finally {
	await browser.close();
}
