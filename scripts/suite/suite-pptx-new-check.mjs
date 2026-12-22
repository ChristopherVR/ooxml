/**
 * File > New in PowerPoint inside the suite: the new presentation opens in a tab and a library item
 * of its own, with the template that was picked, saves there, and leaves the open one unchanged.
 *
 * Run against a served build: bun run build:suite, bun run preview:suite, then
 * SUITE_URL=http://localhost:8123 node scripts/suite/suite-pptx-new-check.mjs
 */
import { createRequire } from 'node:module';
import assert from 'node:assert/strict';
import { fileCommand, ribbonLayoutInit } from './suite-check-init.mjs';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const browser = await chromium.launch();
try {
	const page = await browser.newPage({ viewport: { width: 1440, height: 960 } });
	await page.addInitScript(ribbonLayoutInit);
	page.setDefaultTimeout(20000);
	const errors = [];
	page.on('pageerror', (error) => errors.push(error.message));
	let downloads = 0;
	page.on('download', () => (downloads += 1));
	await page.goto(process.env.SUITE_URL || 'http://127.0.0.1:8123');

	const files = page.locator('#tabs [role=tab][data-open]');
	const slides = page.locator('.pptxv-thumb-item').filter({ visible: true });
	const newSlide = page.getByRole('button', { name: 'New Slide', exact: true });
	const visible = (locator) => locator.filter({ visible: true }).first();

	await page.locator('[data-create=pptx]').click();
	await visible(page.locator('[data-pptx-viewport]')).waitFor();
	await expect(files).toHaveCount(1);
	await visible(newSlide).click();
	await expect(slides).toHaveCount(2);
	await expect(files.first()).toContainText('•');

	await visible(page.locator('[data-tab="file"]')).click();
	await visible(page.getByRole('button', { name: /^Warm Welcome/u })).click();
	await expect(files).toHaveCount(2);
	await expect(slides).toHaveCount(1);
	const [first, second] = [files.nth(0), files.nth(1)];
	await expect(second).toHaveAttribute('aria-selected', 'true');
	// Nobody was asked anything: the first presentation is still open, with its unsaved slide.
	await expect(first).toContainText('•');

	await visible(newSlide).click();
	await fileCommand(page, 'save');
	await expect(page.locator('#save-state')).toHaveText('Saved to this device');
	await first.click();
	await expect(slides).toHaveCount(2);
	await expect(first).toContainText('•');

	assert.equal(downloads, 0, 'a new presentation was downloaded instead of saved');
	assert.deepEqual(errors, []);
	console.log('PowerPoint New: own tab, own library item, the open presentation is unchanged.');
} finally {
	await browser.close();
}
