import { expect, openHome, test } from './support/suite';

test('Visio presentation keeps focus in its dialog without fullscreen', async ({ page }) => {
	await page.addInitScript(() => {
		Object.defineProperty(HTMLElement.prototype, 'requestFullscreen', {
			configurable: true,
			value: undefined,
		});
	});
	await openHome(page);
	await page.locator('[data-create="vsdx"]').click();
	const viewer = page.locator('visio-viewer');
	const viewport = viewer.locator('.viewport');
	await expect(
		viewer.getByRole('button', { name: 'Presentation Mode', exact: true }),
	).toBeEnabled();
	await viewport.focus();
	await page.keyboard.press('F5');
	const presentation = viewer.getByRole('dialog', { name: 'Presentation Mode' });
	const exit = presentation.getByRole('button', {
		name: 'Exit Presentation Mode (Esc)',
		exact: true,
	});
	await expect(presentation).toHaveAttribute('data-fallback', 'true');
	await expect(presentation).toBeFocused();
	await expect(presentation.getByRole('button', { name: 'Previous page' })).toBeDisabled();
	await expect(presentation.getByRole('button', { name: 'Next page' })).toBeDisabled();

	for (const key of ['Tab', 'Tab', 'Shift+Tab']) {
		await page.keyboard.press(key);
		await expect(exit).toBeFocused();
	}
	await page.keyboard.press('Escape');
	await expect(presentation).toBeHidden();
	await expect(viewport).toBeFocused();
});
