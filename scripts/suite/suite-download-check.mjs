import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { fileCommand, ribbonLayoutInit } from './suite-check-init.mjs';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const browser = await chromium.launch({ channel: 'chromium' });
try {
	const page = await browser.newPage();
	await page.addInitScript(ribbonLayoutInit);
	await page.goto(process.env.SUITE_URL || 'http://127.0.0.1:8133');
	await page.locator('[data-create=xlsx]').click();
	const editor = page.locator('xlsx-editor');
	await expect(editor).toBeVisible();

	const notices = page.locator('#workspace-errors li');
	const downloads = [];
	page.on('download', (download) => downloads.push(download));
	await editor.evaluate((element) => {
		const saveBytes = element.saveBytes;
		element.saveBytes = function () {
			this.saveBytes = saveBytes;
			throw new DOMException('Synthetic copy interruption', 'AbortError');
		};
	});

	await fileCommand(page, 'download');
	await expect(notices).toHaveText([
		'Office could not prepare a copy to download. Try downloading it again.',
	]);
	assert.equal(downloads.length, 0);
	await expect(editor).toBeVisible();
	await expect(page.locator('#tabs [role=tab][aria-selected=true]')).toContainText('.xlsx');

	const downloaded = page.waitForEvent('download');
	await fileCommand(page, 'download');
	const copy = await downloaded;
	assert.match(copy.suggestedFilename(), /\.xlsx$/u);
	const bytes = await readFile(await copy.path());
	assert.deepEqual(bytes.subarray(0, 4), Buffer.from([0x50, 0x4b, 3, 4]));
	assert.equal(downloads.length, 1);
	await expect(notices).toHaveCount(1);
	await expect(editor).toBeVisible();
	console.log(
		'Office Download: one visible interruption, no failed download, and a valid XLSX on retry.',
	);
} finally {
	await browser.close();
}
