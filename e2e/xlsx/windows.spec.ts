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

// The windows are the element's own, so one binding covers what the ribbon does with them.
test('View Side by Side: Synchronous Scrolling and Reset Window Position', async ({ page }) => {
	const errors = pageErrors(page);
	await openFixture(page, FRAMEWORKS[0]!, 'excel-custom-views.xlsx');
	await ribbon(page).getByRole('tab', { name: 'View', exact: true }).click();
	const command = (id: string) => ribbon(page).locator(`[data-command="view.${id}"]`);
	const frames = editor(page).locator('.xve-window');
	await clickRibbonControl(page, command('new-window'));
	await expect(command('synchronous-scrolling')).toBeDisabled();
	await clickRibbonControl(page, command('side-by-side'));
	await expect(frames).toHaveCount(2);
	const top = (index: number) =>
		frames
			.nth(index)
			.locator('.xg-scroller')
			.evaluate((scroller) => scroller.scrollTop);
	const scroll = (index: number, by: number) =>
		frames
			.nth(index)
			.locator('.xg-scroller')
			.evaluate((scroller, y) => {
				scroller.scrollTop += y;
			}, by);

	await scroll(0, 200);
	await expect.poll(() => top(1)).toBe(200);
	await clickRibbonControl(page, command('synchronous-scrolling'));
	await scroll(0, 100);
	await expect.poll(() => top(0)).toBe(300);
	expect(await top(1)).toBe(200);
	// Back on, they keep the distance they have now.
	await clickRibbonControl(page, command('synchronous-scrolling'));
	await scroll(1, 60);
	await expect.poll(() => top(0)).toBe(360);

	const height = async (index: number) => (await frames.nth(index).boundingBox())!.height;
	const bar = editor(page).getByRole('separator', { name: 'Resize the windows' });
	const at = (await bar.boundingBox())!;
	await page.mouse.move(at.x + at.width / 2, at.y + at.height / 2);
	await page.mouse.down();
	await page.mouse.move(at.x + at.width / 2, at.y + at.height / 2 - 60, { steps: 4 });
	await page.mouse.up();
	await expect.poll(async () => (await height(1)) - (await height(0))).toBeGreaterThan(80);
	await clickRibbonControl(page, command('reset-window-position'));
	await expect
		.poll(async () => Math.abs((await height(1)) - (await height(0))))
		.toBeLessThanOrEqual(2);
	expect(errors).toEqual([]);
});
