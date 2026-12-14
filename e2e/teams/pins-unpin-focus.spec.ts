import { expect, test } from '@playwright/test';

test('keyboard Unpin returns focus to the remaining pin count', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=unpin-focus-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	for (const text of ['First test note', 'Second test note']) {
		await composer.fill(text);
		await composer.press('Enter');
		const post = page.locator('office-ui-chat-list .msg', { hasText: text });
		await post.hover();
		await post.getByRole('button', { name: 'Pin', exact: true }).click();
	}
	const pins = page.getByRole('region', { name: 'Pinned messages', exact: true });
	await pins.getByRole('button', { name: '2 pinned', exact: true }).press('Enter');
	const list = pins.getByRole('list');
	await list
		.getByRole('button', { name: 'Unpin message from Ada: Second test note', exact: true })
		.press('Enter');
	const remaining = pins.getByRole('button', { name: '1 pinned', exact: true });
	await expect(remaining).toBeFocused();
	await expect(remaining).toHaveAttribute('aria-expanded', 'true');
	await expect(list.getByRole('listitem')).toHaveCount(1);
	await expect(list).toContainText('First test note');
});
