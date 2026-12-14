import { expect, openHome, test } from './support/suite';

test('Visio Page Setup reaches its categories with the keyboard', async ({ page }) => {
	await openHome(page);
	await page.locator('[data-create="vsdx"]').click();
	const viewer = page.locator('visio-viewer');
	await viewer.getByRole('tab', { name: 'Design', exact: true }).click();
	await viewer.locator('office-ui-ribbon-group[launcher="page-setup-dialog"] .launcher').click();
	const dialog = viewer.locator('.page-setup-dialog');
	const categories = dialog.getByRole('tablist').getByRole('tab');
	const first = categories.first();
	const second = categories.nth(1);
	const last = categories.last();
	await expect(first).toHaveText('Print Setup');
	await expect(first).toHaveAttribute('aria-selected', 'true');
	await first.focus();

	for (const [key, target] of [
		['ArrowRight', second],
		['ArrowLeft', first],
		['ArrowLeft', last],
		['ArrowRight', first],
		['End', last],
		['Home', first],
	] as const) {
		await page.keyboard.press(key);
		await expect(target).toBeFocused();
		await expect(target).toHaveAttribute('aria-selected', 'true');
		const label = await target.innerText();
		await expect(dialog.getByRole('tabpanel', { name: label, exact: true })).toBeVisible();
		await expect(dialog.getByRole('tabpanel')).toHaveCount(1);
	}
	await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
	await expect(dialog.getByRole('dialog', { name: 'Page Setup', exact: true })).toBeHidden();
	await expect(viewer.getByRole('tablist', { name: 'Pages' }).getByRole('tab')).toHaveCount(1);
});
