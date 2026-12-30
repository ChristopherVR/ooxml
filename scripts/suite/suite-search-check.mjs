import { createRequire } from 'node:module';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const base = process.env.SUITE_URL || 'http://127.0.0.1:8133';
const browser = await chromium.launch({ channel: 'chromium' });

async function blankHome(searchShortcut = true) {
	const page = await browser.newPage({ viewport: { width: 390, height: 844 } });
	await page.addInitScript((enabled) => {
		globalThis.ooxmlSkipStart = true;
		localStorage.setItem('ooxml-suite-settings', JSON.stringify({ searchShortcut: enabled }));
	}, searchShortcut);
	await page.route('**/ai-config.json', (route) => route.fulfill({ json: { enabled: false } }));
	await page.goto(base);
	// The asynchronous workspace bootstrap wires the shortcut after navigation.
	await expect(page.locator('body')).toHaveAttribute('data-shell-ready', /.*/u);
	await expect(page.locator('#launcher-toggle')).toBeVisible();
	return page;
}

try {
	const page = await blankHome();
	const opener = page.locator('#mobile-search-toggle');
	const launcher = page.locator('#launcher-toggle');
	const search = page.locator('#search');
	await expect(opener).toBeVisible();
	await expect(search).toBeHidden();

	await launcher.press('/');
	await expect(opener).toHaveAttribute('aria-expanded', 'true');
	await expect(search).toBeFocused();
	await search.fill('synthetic filter');
	await search.press('End');
	await search.press('/');
	await expect(search).toHaveValue('synthetic filter/');

	await search.press('Escape');
	await expect(opener).toHaveAttribute('aria-expanded', 'false');
	await expect(search).toBeHidden();
	await expect(opener).toBeFocused();

	await opener.press('Enter');
	await expect(search).toBeFocused();
	await expect(search).toHaveValue('synthetic filter/');
	await search.press('Escape');

	await page.setViewportSize({ width: 1200, height: 850 });
	await expect(opener).toBeHidden();
	await expect(search).toBeVisible();
	await launcher.press('/');
	await expect(search).toBeFocused();
	await expect(page.locator('body')).not.toHaveClass(/\bsearch-expanded\b/u);
	await page.close();

	const disabled = await blankHome(false);
	const disabledLauncher = disabled.locator('#launcher-toggle');
	await disabledLauncher.press('/');
	await expect(disabledLauncher).toBeFocused();
	await expect(disabled.locator('#search')).toBeHidden();
	await disabled.close();
	console.log(
		'Office search: narrow shortcut, literal slash, Escape focus, retained query, desktop and disabled shortcut passed.',
	);
} finally {
	await browser.close();
}
