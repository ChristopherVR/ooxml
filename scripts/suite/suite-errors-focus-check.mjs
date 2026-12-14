import { createRequire } from 'node:module';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const browser = await chromium.launch({ channel: 'chromium' });

try {
	const page = await browser.newPage({ viewport: { width: 1200, height: 850 } });
	await page.addInitScript(() => (globalThis.ooxmlSkipStart = true));
	await page.route('**/ai-config.json', (route) => route.fulfill({ json: { enabled: false } }));
	await page.goto(process.env.SUITE_URL || 'http://127.0.0.1:8133');
	await expect(page.locator('body')).toHaveAttribute('data-shell-ready', '');

	const panel = page.locator('#workspace-error-panel');
	const dismiss = panel.getByRole('button', { name: 'Dismiss errors', exact: true });
	const search = page.locator('#search');
	const launcher = page.locator('#launcher-toggle');
	const showError = async () => {
		await page.evaluate(() => {
			window.dispatchEvent(new ErrorEvent('error', { message: 'Synthetic workspace error' }));
		});
		await expect(dismiss).toBeVisible();
		await expect(panel.locator('li')).toHaveCount(1);
	};

	await showError();
	await search.focus();
	await dismiss.press('Enter');
	await expect(panel).toBeHidden();
	await expect(search).toBeFocused();

	await showError();
	await search.focus();
	await dismiss.focus();
	await page.setViewportSize({ width: 390, height: 844 });
	await expect(search).toBeHidden();
	await expect(dismiss).toBeFocused();
	await dismiss.press('Enter');
	await expect(panel).toBeHidden();
	await expect(launcher).toBeFocused();

	await page.setViewportSize({ width: 1200, height: 850 });
	await showError();
	await launcher.focus();
	await dismiss.focus();
	await search.focus();
	await dismiss.evaluate((button) => button.click());
	await expect(panel).toBeHidden();
	await expect(search).toBeFocused();
	console.log('Office errors: original focus, hidden-control fallback and no focus theft passed.');
} finally {
	await browser.close();
}
