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

test('names attachment-only drafts before and after reload and resumes the right thread', async ({
	page,
}) => {
	const room = `draft-attachment-names-${Date.now()}`;
	await page.goto(`/?local=1&name=Ada&room=${room}`);
	const general = page.getByRole('heading', { name: '# General', exact: true });
	await expect(general).toBeVisible({ timeout: 15_000 });
	const root = await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		return client.workspace.chat.post(client.getState().selectedChannelId, {
			text: 'Quarterly review thread',
		})!.id;
	});
	const fixture = (name: string) => ({
		name,
		mimeType: 'application/octet-stream',
		buffer: Buffer.from('synthetic file contents'),
	});
	await page
		.locator('office-ui-chat-composer input[type=file]')
		.setInputFiles(fixture('Quarterly budget.xlsx'));
	const post = page.locator(`[data-message-id="${root}"]`);
	await post.hover();
	await post.getByRole('button', { name: 'Reply', exact: true }).click();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	await thread
		.locator('office-ui-chat-composer input[type=file]')
		.setInputFiles(fixture('Review notes.docx'));
	await thread.getByRole('button', { name: 'Close thread', exact: true }).click();

	const openDrafts = () => page.getByRole('button', { name: 'Drafts', exact: true }).click();
	const drafts = page.getByRole('region', { name: 'Drafts', exact: true });
	const review = drafts.getByRole('button', {
		name: 'Resume draft in General: Review notes.docx',
		exact: true,
	});
	const expectDraftRows = async () => {
		for (const filename of ['Quarterly budget.xlsx', 'Review notes.docx']) {
			const row = drafts.getByRole('listitem').filter({ hasText: filename });
			await expect(row.getByText(filename, { exact: true })).toBeVisible();
			await expect(
				row.getByRole('button', { name: 'Discard draft', exact: true }),
			).toHaveAccessibleDescription(`# General ${filename}`);
		}
		await expect(review).toBeVisible();
	};

	await openDrafts();
	await expectDraftRows();
	await expect
		.poll(() => page.evaluate((id) => localStorage.getItem(`teams:doc:2:${id}`), room))
		.not.toBeNull();
	await page.reload();
	await expect(general).toBeVisible({ timeout: 15_000 });
	await openDrafts();
	await expectDraftRows();

	await review.press('Enter');
	await expect(thread.getByText('Quarterly review thread', { exact: true })).toBeVisible();
	await expect(
		thread.getByRole('button', { name: 'Discard missing Review notes.docx', exact: true }),
	).toBeVisible();
	await expect(thread.getByRole('textbox', { name: 'Message', exact: true })).toBeFocused();
	await expect(thread.getByRole('button', { name: 'Send message', exact: true })).toBeDisabled();
});

for (const row of [0, 1])
	test(`keeps keyboard focus in Drafts when discarding row ${row + 1}`, async ({ page }) => {
		await page.goto(`/?local=1&name=Ada&room=discard-draft-focus-${Date.now()}`);
		await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
			timeout: 15_000,
		});
		const root = await page.locator('teams-app').evaluate((element) => {
			const client = (element as TeamsApp).client!;
			return client.workspace.chat.post(client.getState().selectedChannelId, {
				text: 'Project planning',
			})!.id;
		});
		await page.getByRole('textbox', { name: 'Message', exact: true }).fill('Unsent post');
		const post = page.locator(`[data-message-id="${root}"]`);
		await post.hover();
		await post.getByRole('button', { name: 'Reply', exact: true }).click();
		const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
		await thread.getByRole('textbox', { name: 'Message', exact: true }).fill('Unsent reply');
		await thread.getByRole('button', { name: 'Close thread', exact: true }).click();
		await page.getByRole('button', { name: 'Drafts', exact: true }).click();

		const drafts = page.getByRole('region', { name: 'Drafts', exact: true });
		const discard = drafts.getByRole('button', { name: 'Discard draft', exact: true });
		const dialog = page.getByRole('alertdialog');
		await discard.nth(row).press('Enter');
		await dialog.getByRole('button', { name: 'Cancel', exact: true }).press('Enter');
		await expect(discard.nth(row)).toBeFocused();
		await expect(discard).toHaveCount(2);

		await discard.nth(row).press('Enter');
		await dialog.getByRole('button', { name: 'Discard', exact: true }).press('Enter');
		await expect(discard).toHaveCount(1);
		await expect(drafts.getByRole('button', { name: /^Resume draft/ })).toBeFocused();

		await discard.press('Enter');
		await dialog.getByRole('button', { name: 'Discard', exact: true }).press('Enter');
		await expect(discard).toHaveCount(0);
		await expect(drafts.getByRole('heading', { name: 'Drafts', exact: true })).toBeFocused();
	});
