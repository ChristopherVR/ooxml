import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('preserves post and thread drafts, finds them centrally and requires restored files', async ({
	page,
}) => {
	const room = `drafts-${Date.now()}`;
	await page.goto(`/?local=1&name=Ada&room=${room}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	const root = await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		return client.workspace.chat.post(client.getState().selectedChannelId, {
			text: 'Draft discussion',
		})!.id;
	});
	await page.getByRole('textbox', { name: 'Message', exact: true }).fill('Unsent channel post');
	await page.locator('office-ui-chat-composer input[type=file]').setInputFiles({
		name: 'Budget.xlsx',
		mimeType: 'application/octet-stream',
		buffer: Buffer.from('draft attachment bytes'),
	});
	await page.locator(`[data-message-id="${root}"]`).hover();
	await page
		.locator(`[data-message-id="${root}"]`)
		.getByRole('button', { name: 'Reply', exact: true })
		.click();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	await thread.getByRole('textbox', { name: 'Message', exact: true }).fill('Unsent thread reply');
	await thread.getByRole('button', { name: 'Close thread', exact: true }).click();
	await expect(page.getByRole('textbox', { name: 'Message', exact: true })).toHaveValue(
		'Unsent channel post',
	);
	await expect(page.getByRole('button', { name: 'Remove Budget.xlsx', exact: true })).toBeVisible();
	expect(
		await page
			.locator('teams-app')
			.evaluate(async (element) => (element as TeamsApp).client!.getState().draft.files[0]!.text()),
	).toBe('draft attachment bytes');
	await page.getByRole('button', { name: 'Drafts', exact: true }).click();
	const drafts = page.getByRole('region', { name: 'Drafts', exact: true });
	await expect(drafts.getByText('Unsent channel post', { exact: true })).toBeVisible();
	await expect(drafts.getByText('Unsent thread reply', { exact: true })).toBeVisible();
	await drafts
		.getByRole('button', { name: 'Resume draft in General: Unsent thread reply' })
		.click();
	await expect(thread.getByRole('textbox', { name: 'Message', exact: true })).toHaveValue(
		'Unsent thread reply',
	);
	await thread.getByRole('button', { name: 'Send message', exact: true }).click();
	await expect(thread.getByText('Unsent thread reply', { exact: true })).toBeVisible();
	await expect
		.poll(() => page.evaluate((room) => localStorage.getItem(`teams:doc:2:${room}`), room))
		.not.toBeNull();
	await page.reload();
	await expect(page.getByRole('textbox', { name: 'Message', exact: true })).toHaveValue(
		'Unsent channel post',
	);
	await expect(page.getByRole('button', { name: 'Send message', exact: true })).toBeDisabled();
	await expect(
		page.getByRole('button', { name: 'Discard missing Budget.xlsx', exact: true }),
	).toBeVisible();
	await page.getByRole('button', { name: 'Discard missing Budget.xlsx', exact: true }).click();
	await page.getByRole('button', { name: 'Send message', exact: true }).click();
	await expect(page.getByText('Unsent channel post', { exact: true })).toBeVisible();
	await page.getByRole('button', { name: 'Drafts', exact: true }).click();
	await expect(drafts.getByText('No unsent drafts.', { exact: true })).toBeVisible();
});

test('resumes a direct chat draft in Chat and focuses the unsent message', async ({
	page,
	context,
}) => {
	const room = `direct-drafts-${Date.now()}`;
	const colleague = await context.newPage();
	await colleague.goto(`/?local=1&name=Bob&room=${room}`);
	await expect(colleague.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.goto(`/?local=1&name=Ada&room=${room}`);
	const rail = page.getByRole('navigation', { name: 'App bar', exact: true });
	await rail.getByRole('button', { name: 'Chat', exact: true }).click();
	await page
		.locator('office-ui-chat-sidebar')
		.getByRole('button', { name: 'New chat', exact: true })
		.click();
	const dialog = page.getByRole('dialog', { name: 'New chat', exact: true });
	await dialog.getByRole('checkbox', { name: /Bob/u }).check();
	await dialog.getByRole('button', { name: 'Start chat', exact: true }).click();
	await expect(page.getByRole('heading', { name: 'Bob', exact: true })).toBeVisible();
	const message = page.getByRole('textbox', { name: 'Message', exact: true });
	await message.fill('Unsent chat message');
	await rail.getByRole('button', { name: 'Drafts', exact: true }).click();
	const drafts = page.getByRole('region', { name: 'Drafts', exact: true });
	const resume = drafts.getByRole('button', { name: 'Resume draft in Bob: Unsent chat message' });
	await expect(resume.getByText('Bob', { exact: true })).toBeVisible();
	await resume.click();
	await expect(page.locator('office-ui-chat-sidebar')).toBeVisible();
	await expect(page.getByRole('heading', { name: 'Bob', exact: true })).toBeVisible();
	await expect(message).toHaveValue('Unsent chat message');
	await expect(message).toBeFocused();
});

test('resuming a channel draft on a phone opens the composer instead of the channel list', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=compact-drafts-${Date.now()}`);
	const rail = page.getByRole('navigation', { name: 'App bar', exact: true });
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.setViewportSize({ width: 390, height: 844 });
	const message = page.getByRole('textbox', { name: 'Message', exact: true });
	await message.fill('Unsent phone message');
	await rail.getByRole('button', { name: 'More', exact: true }).click();
	await page
		.getByRole('dialog', { name: 'More apps' })
		.getByRole('button', { name: 'Drafts', exact: true })
		.click();
	await page.getByRole('button', { name: 'Resume draft in General: Unsent phone message' }).click();
	await expect(message).toBeVisible();
	await expect(message).toHaveValue('Unsent phone message');
	await expect(message).toBeFocused();
});
