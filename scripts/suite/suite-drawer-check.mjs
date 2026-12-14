import { createRequire } from 'node:module';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');

async function checkDrawer(browser, reducedMotion) {
	const page = await browser.newPage({ viewport: { width: 390, height: 844 }, reducedMotion });
	try {
		await page.addInitScript(() => (globalThis.ooxmlSkipStart = true));
		await page.route('**/ai-config.json', (route) => route.fulfill({ json: { enabled: false } }));
		await page.goto(process.env.SUITE_URL || 'http://127.0.0.1:8133');

		const body = page.locator('body');
		const launcher = page.locator('#launcher-toggle');
		const sidebar = page.locator('.workspace-sidebar');
		const home = page.locator('#rail [data-home]');
		await expect(body).toHaveAttribute('data-drawer', 'true');
		await expect(body).toHaveAttribute('data-ai', 'off');
		await expect(body).toHaveAttribute('data-shell-ready', '');
		await expect(sidebar).toHaveAttribute('inert', '');
		await expect(home).toBeHidden();

		await launcher.press('Enter');
		await expect(launcher).toHaveAttribute('aria-expanded', 'true');
		await expect(sidebar).not.toHaveAttribute('inert', '');
		await expect(home).toBeFocused();
		await page.keyboard.press('Escape');
		await expect(launcher).toHaveAttribute('aria-expanded', 'false');
		await expect(sidebar).toHaveAttribute('inert', '');
		await expect(launcher).toBeFocused();

		await launcher.press('Enter');
		await page.keyboard.press('Escape');
		await expect(home).toBeHidden();
		await expect(launcher).toBeFocused();

		await launcher.press('Enter');
		await page.setViewportSize({ width: 1000, height: 844 });
		await expect(body).toHaveAttribute('data-drawer-open', 'false');
		await expect(sidebar).not.toHaveAttribute('inert', '');
		await expect(home).toBeVisible();
		await expect(launcher).toHaveAttribute('popovertarget', /.+/u);
		const search = page.locator('#search');
		await search.focus();
		await expect(search).toBeFocused();
		console.log(`Office drawer passed with motion preference: ${reducedMotion}.`);
	} finally {
		await page.close();
	}
}

const browser = await chromium.launch({ channel: 'chromium' });
try {
	await checkDrawer(browser, 'no-preference');
	await checkDrawer(browser, 'reduce');
} finally {
	await browser.close();
}
