import { expect, test } from '@playwright/test';

test('Escape from a focused thread message closes the thread and preserves the draft', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=thread-row-escape-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Synthetic release planning');
	await composer.press('Enter');
	const post = page.getByRole('article').filter({ hasText: 'Synthetic release planning' });
	await post.focus();
	await post.getByRole('button', { name: 'Reply', exact: true }).press('Enter');

	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const draft = thread.getByRole('textbox', { name: 'Message', exact: true });
	await draft.fill('Synthetic first reply');
	await draft.press('Enter');
	const threadReply = thread.getByRole('article').filter({ hasText: 'Synthetic first reply' });
	await expect(threadReply).toBeVisible();
	await draft.fill('Keep this unsent reply');
	await draft.press('Shift+F6');
	await expect(threadReply).toBeFocused();
	await page.keyboard.press('Shift+Escape');
	await expect(threadReply).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(thread).toHaveCount(0);
	const opener = page.getByRole('button', { name: '1 reply', exact: true });
	await expect(opener).toBeFocused();
	await opener.press('Enter');
	await expect(draft).toHaveValue('Keep this unsent reply');
});
