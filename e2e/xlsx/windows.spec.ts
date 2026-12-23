import { expect, test } from '@playwright/test';
import { openFixture } from './fixture-files';
import { clickRibbonControl, editor, FRAMEWORKS, pageErrors, ribbon } from './helpers';

// View > Window: two windows on one workbook, in every binding.
for (const framework of FRAMEWORKS)
	test(`${framework}: New Window, Arrange All and Switch Windows`, async ({ page }) => {
		const errors = pageErrors(page);
		await openFixture(page, framework, 'excel-custom-views.xlsx');
		await ribbon(page).getByRole('tab', { name: 'View', exact: true }).click();
		const command = (id: string) => ribbon(page).locator(`[data-command="view.${id}"]`);
		const frames = editor(page).locator('.xve-window');
		await expect(command('arrange-all')).toBeDisabled();

		await clickRibbonControl(page, command('new-window'));
		await expect(frames).toHaveCount(1);
		await expect(frames.first()).toHaveAttribute('aria-label', /:2$/);

		await clickRibbonControl(page, command('arrange-all'));
		const dialog = editor(page).locator('[data-dialog="arrange-windows"]');
		await dialog.getByLabel('Vertical', { exact: true }).check();
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(frames).toHaveCount(2);
		const boxes = await frames.evaluateAll((nodes) =>
			nodes.map((node) => node.getBoundingClientRect().toJSON() as DOMRect),
		);
		expect(Math.abs(boxes[0]!.width - boxes[1]!.width)).toBeLessThan(2);
		expect(boxes[1]!.left).toBeGreaterThanOrEqual(boxes[0]!.right - 2);

		// The second frame is the first window: a press on it gives it the focus, and its zoom is its own.
		await frames
			.nth(1)
			.locator('.xve-window-body')
			.click({ position: { x: 90, y: 60 }, force: true });
		await expect(frames.nth(1)).toHaveAttribute('data-active', '');
		await expect(frames.nth(1)).toHaveAttribute('aria-label', /:1$/);
		await expect(frames.nth(1).locator('[part~="grid"]')).toHaveCount(1);

		// What is typed in one window shows in the other.
		await page.keyboard.type('both');
		await page.keyboard.press('Enter');
		await expect(frames.nth(0).locator('.xg-c', { hasText: 'both' })).toHaveCount(1);
		await expect(frames.nth(1).locator('.xg-c', { hasText: 'both' })).toHaveCount(1);

		await clickRibbonControl(page, command('switch-windows'));
		const menu = editor(page).getByRole('menu', { name: 'Switch Windows' });
		await expect(menu.getByRole('menuitemcheckbox')).toHaveCount(2);
		await menu.getByRole('menuitemcheckbox', { name: /:2$/ }).click();
		await expect(frames.nth(0)).toHaveAttribute('data-active', '');
		await frames
			.nth(0)
			.getByRole('button', { name: /^Close/ })
			.click();
		await expect(frames).toHaveCount(0);
		expect(errors).toEqual([]);
	});
