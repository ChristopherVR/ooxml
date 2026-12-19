import { expect, test } from '@playwright/test';
import { openSample, dialogByHeading } from './helpers';

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: View > Zoom sets a percentage and fits the page width`, async ({ page }) => {
		await page.setViewportSize({ width: 1700, height: 900 });
		await openSample(page, framework);
		const editor = page.locator('docx-editor');
		await editor.locator('[role="tab"][data-tab="view"]').click();
		await editor.getByRole('button', { name: 'Zoom dialog' }).click();
		const dialog = dialogByHeading(editor, 'Zoom');
		await expect(dialog).toBeVisible();
		await dialog.getByLabel('Percent', { exact: true }).fill('75');
		await dialog.getByRole('button', { name: 'OK' }).click();
		await expect(dialog).toBeHidden();
		await expect(editor.locator('.dve-status')).toContainText('75%');
		await editor.getByRole('button', { name: 'Zoom dialog' }).click();
		const field = dialog.getByLabel('Percent', { exact: true });
		const preview = dialog.locator('.dve-zoom-preview');
		await field.fill('500');
		await expect(preview).toHaveCSS('font-size', '70px');
		await dialog.getByLabel('Page width', { exact: true }).check();
		await expect(preview).not.toHaveCSS('font-size', '70px');
		const displayedFitPercent = await field.inputValue();
		expect(displayedFitPercent).not.toBe('500');
		const previewSize = await preview.evaluate((el) => getComputedStyle(el).fontSize);
		await dialog.getByRole('button', { name: 'OK' }).click();
		await expect(editor.locator('.dve-status')).not.toContainText('75%');
		await editor.getByRole('button', { name: 'Zoom dialog' }).click();
		const applied = Number(await field.inputValue());
		expect(Number(displayedFitPercent)).toBe(applied);
		expect(previewSize).toBe(`${Math.round((applied / 100) * 14)}px`);
		await page.keyboard.press('Escape');
		await expect(dialog).toBeHidden();
	});
}
