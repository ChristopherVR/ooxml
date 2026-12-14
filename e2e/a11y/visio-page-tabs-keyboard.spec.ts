import { expect, openHome, test } from './support/suite';

test('Visio horizontal page tabs leave vertical arrow keys to the browser', async ({ page }) => {
	await openHome(page);
	await page.locator('[data-create="vsdx"]').click();
	const viewer = page.locator('visio-viewer');
	const tabs = viewer.getByRole('tablist', { name: 'Pages' });
	const pages = tabs.getByRole('tab');
	await expect(pages).toHaveCount(1);
	await viewer.getByRole('button', { name: 'Insert Page', exact: true }).click();
	await expect(pages).toHaveCount(2);
	await expect(viewer.locator('svg.paper [data-shape-id]')).toHaveCount(0);
	const first = pages.first();
	const last = pages.last();
	await first.click();
	await expect(first).toBeFocused();
	await tabs.evaluate((list) => {
		list.addEventListener('keydown', (event) => {
			if (!(event instanceof KeyboardEvent)) return;
			list.setAttribute('data-observed-key', event.key);
			list.setAttribute('data-observed-canceled', String(event.defaultPrevented));
		});
	});

	for (const key of ['ArrowDown', 'ArrowUp']) {
		await page.keyboard.press(key);
		await expect(tabs).toHaveAttribute('data-observed-key', key);
		await expect(tabs).toHaveAttribute('data-observed-canceled', 'false');
		await expect(first).toHaveAttribute('aria-selected', 'true');
		await expect(first).toBeFocused();
	}

	for (const [key, selected] of [
		['ArrowRight', last],
		['ArrowLeft', first],
		['End', last],
		['Home', first],
	] as const) {
		await page.keyboard.press(key);
		await expect(selected).toHaveAttribute('aria-selected', 'true');
		await expect(selected).toBeFocused();
	}
	await expect(pages).toHaveCount(2);
	await expect(viewer.locator('svg.paper [data-shape-id]')).toHaveCount(0);
});
