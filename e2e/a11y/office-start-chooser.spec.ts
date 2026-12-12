import { expect, test } from '@playwright/test';

test.beforeEach(async ({ context }) => {
	await context.route(
		(url) => /^https?:$/u.test(url.protocol) && url.hostname !== '127.0.0.1',
		(route) => route.abort(),
	);
});

test('the product chooser contains keyboard focus and returns it to the launcher', async ({
	page,
}) => {
	await page.goto('/?suite');
	await expect(page.locator('[data-create="docx"]')).toBeVisible();
	const launcher = page.getByRole('button', { name: 'Open app launcher' });
	const chooseSites = page.getByRole('button', { name: 'Product sites and demos' });
	const chooser = page.getByRole('dialog', { name: 'Where would you like to start?' });
	const office = chooser.getByRole('button', { name: /OOXML Office/u });
	const theme = chooser.getByRole('button', { name: /^Switch to .* mode$/u });
	const last = chooser.getByRole('button', { name: /^Release notes/u });

	await launcher.press('Enter');
	await chooseSites.press('Enter');
	await expect(office).toBeFocused();
	expect(await chooser.boundingBox()).toEqual({ x: 0, y: 0, ...page.viewportSize() });

	await last.focus();
	await page.keyboard.press('Tab');
	await expect(theme).toBeFocused();
	await page.keyboard.press('Shift+Tab');
	await expect(last).toBeFocused();
	await page.locator('#launcher-toggle').evaluate((opener) => opener.focus());
	await expect(last).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(chooser).toBeHidden();
	await expect(launcher).toBeFocused();
	await expect(chooseSites).toBeHidden();

	await page.keyboard.press('Enter');
	await chooseSites.press('Enter');
	await chooser.getByRole('button', { name: 'Close', exact: true }).press('Enter');
	await expect(chooser).toBeHidden();
	await expect(launcher).toBeFocused();
	await expect(page.locator('[data-create="docx"]')).toBeVisible();
});

test('the narrow initial chooser still requires picking a destination', async ({ page }) => {
	await page.setViewportSize({ width: 390, height: 680 });
	await page.goto('/');
	const chooser = page.getByRole('dialog', { name: 'Where would you like to start?' });
	const office = chooser.getByRole('button', { name: /OOXML Office/u });
	await expect(office).toBeFocused();
	expect(await chooser.boundingBox()).toEqual({ x: 0, y: 0, ...page.viewportSize() });
	await expect(chooser.getByRole('button', { name: 'Close', exact: true })).toHaveCount(0);
	await page.keyboard.press('Escape');
	await expect(chooser).toBeVisible();
	const theme = chooser.getByRole('button', { name: /^Switch to .* mode$/u });
	const before = await theme.getAttribute('aria-label');
	await theme.press('Enter');
	await expect(theme).not.toHaveAttribute('aria-label', before ?? '');
	await office.press('Enter');
	await expect(chooser).toBeHidden();
	await expect(page.locator('[data-create="docx"]')).toBeVisible();
});
