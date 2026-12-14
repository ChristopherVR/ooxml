import { createRequire } from 'node:module';
import { ribbonLayoutInit } from './suite-check-init.mjs';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const browser = await chromium.launch({ channel: 'chromium' });
try {
	const page = await browser.newPage({ viewport: { width: 1440, height: 960 } });
	await page.addInitScript(ribbonLayoutInit);
	await page.route('**/ai-config.json', (route) => route.fulfill({ json: { enabled: false } }));
	await page.goto(process.env.SUITE_URL || 'http://127.0.0.1:8133');
	await page.locator('[data-create=docx]').click();

	const editor = page.locator('docx-editor [contenteditable=true]').first();
	const tab = page.locator('#tabs [role=tab][data-open][aria-selected=true]');
	const search = page.locator('#search');
	await expect(tab).toBeVisible();
	await expect(page.locator('#status')).toHaveText(/^(?:Ready|Local|Saved)/u);
	const addEdit = async (text) => {
		await expect(page.locator('#save')).toBeEnabled();
		await editor.click();
		await page.keyboard.press('End');
		await page.keyboard.type(text);
		await expect(editor).toContainText(text.trim());
		await expect(tab).toContainText('•');
	};
	const saveFrom = async (control) => {
		await control.focus();
		await expect(control).toBeFocused();
		await page.keyboard.press('Control+s');
		await expect(tab).not.toContainText('•');
		await expect(control).toBeFocused();
	};

	await addEdit('Synthetic first edit.');
	await saveFrom(tab);
	await addEdit(' Synthetic second edit.');
	await saveFrom(search);
	console.log('Office save: the selected tab and an outside control both retain keyboard focus.');
} finally {
	await browser.close();
}
