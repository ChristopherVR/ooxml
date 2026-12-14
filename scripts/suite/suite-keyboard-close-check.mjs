import { createRequire } from 'node:module';
import { ribbonLayoutInit } from './suite-check-init.mjs';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const browser = await chromium.launch({ channel: 'chromium' });
try {
	const page = await browser.newPage({ viewport: { width: 1440, height: 960 } });
	await page.addInitScript(ribbonLayoutInit);
	await page.goto(process.env.SUITE_URL || 'http://127.0.0.1:8133');

	const home = page.locator('#rail [data-home]');
	const selected = page.locator('#tabs [role=tab][aria-selected=true]');
	const closes = page.locator('#tabs [data-close]');
	const create = async (count) => {
		await home.click();
		await page.locator('[data-create=docx]').click();
		await expect(closes).toHaveCount(count);
		await expect(page.locator('docx-editor [contenteditable=true]').last()).toBeVisible();
	};

	await create(1);
	await create(2);
	await closes.last().press('Enter');
	await expect(closes).toHaveCount(1);
	await expect(selected).toBeFocused();

	// A real edit makes save refresh the tab strip while the keyboard close is in flight.
	await page.locator('docx-editor [contenteditable=true]').first().click();
	await page.keyboard.type('Keep this edit when closing.');
	const editedId = await closes.first().getAttribute('data-close');
	await closes.first().press('Space');
	await expect(closes).toHaveCount(0);
	await expect(home).toBeFocused();
	await page.locator(`#files [data-open="${editedId}"]`).click();
	await expect(page.locator('docx-editor [contenteditable=true]').first()).toContainText(
		'Keep this edit when closing.',
	);
	await closes.first().press('Enter');
	await expect(closes).toHaveCount(0);

	await create(1);
	await create(2);
	await closes.first().press('Enter');
	await expect(closes).toHaveCount(1);
	await expect(selected).toBeFocused();

	// Move to a different real control before the asynchronous save finishes.
	const search = page.locator('#search');
	await closes.first().evaluate((button) => {
		button.addEventListener(
			'click',
			() => queueMicrotask(() => document.querySelector('#search').focus()),
			{
				once: true,
			},
		);
	});
	await closes.first().press('Enter');
	await expect(closes).toHaveCount(0);
	await expect(search).toBeFocused();
	console.log(
		'Office keyboard close: remaining tab, edited final tab, inactive tab and no focus theft passed.',
	);
} finally {
	await browser.close();
}
