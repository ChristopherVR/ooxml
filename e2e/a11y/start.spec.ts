// Use Playwright's default context. The workspace fixtures normally skip the start page.
import { expect, test } from '@playwright/test';
import { axeViolations } from './support/axe';

test('the start page works by keyboard and returns focus when reopened', async ({ page }) => {
	await page.goto('/');
	const start = page.locator('#start-screen');
	const open = start.getByRole('button', { name: 'Open workspace' });
	await expect(open).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(open).toBeVisible();
	await page.keyboard.press('Enter');
	await expect(start).toBeHidden();

	const launcher = page.getByRole('button', { name: 'Open app launcher' });
	await launcher.press('Enter');
	await page.getByRole('button', { name: 'Product sites and demos' }).press('Enter');
	await expect(start).toHaveRole('dialog');
	await expect(open).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(start).toBeHidden();
	await expect(launcher).toBeFocused();
});

test('the start page previews Visio and Teams on hover and keyboard focus', async ({ page }) => {
	await page.setViewportSize({ width: 1440, height: 900 });
	await page.goto('/');
	const visio = page.locator('.start-card[data-start="vsdx"]');
	const teams = page.locator('.start-card[data-start="teams"]');
	const diagram = page.locator('.peek-visio');
	const chat = page.locator('.peek-teams');
	await visio.hover();
	await expect(diagram).toHaveCSS('opacity', '1');
	await teams.hover();
	await expect(chat).toHaveCSS('opacity', '1');
	await expect(diagram).toHaveCSS('opacity', '0');

	// A pointer resting on Teams should not obscure Visio when tabbing back.
	await teams.press('Shift+Tab');
	await expect(visio).toBeFocused();
	await expect(diagram).toHaveCSS('opacity', '1');
	await expect(chat).toHaveCSS('opacity', '0');
	await page.mouse.move(0, 0);
	await page.keyboard.press('Tab');
	await expect(teams).toBeFocused();
	await expect(chat).toHaveCSS('opacity', '1');
});

test('the start page reflows in both themes and respects reduced motion', async ({ page }) => {
	await page.setViewportSize({ width: 320, height: 568 });
	await page.emulateMedia({ reducedMotion: 'reduce' });
	await page.goto('/');
	const start = page.locator('#start-screen');
	await expect(start.getByRole('link', { name: /Word/ })).toBeVisible();
	await expect(start.locator('.sheet-word')).toHaveCSS('animation-name', 'none');
	for (const mode of ['dark', 'light']) {
		await expect(page.locator('html')).toHaveAttribute('data-theme', mode);
		expect(await start.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true);
		expect(await axeViolations(page)).toEqual([]);
		if (mode === 'dark') await start.getByRole('button', { name: 'Switch to light mode' }).click();
	}
});
