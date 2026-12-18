import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('opens channel threads, synchronizes replies and retains deleted parents', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=threads-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	const ids = await page.locator('teams-app').evaluate(async (element) => {
		const client = (element as TeamsApp).client!;
		client.createChannel('Threads');
		await new Promise((resolve) => setTimeout(resolve, 0));
		const channel = client.getState().selectedChannelId;
		const root = client.workspace.chat.post(channel, { text: 'Budget discussion' })!;
		const child = client.workspace.chat.post(channel, {
			text: 'Initial review',
			replyTo: root.id,
		})!;
		client.workspace.chat.post(channel, { text: 'Nested review', replyTo: child.id });
		return { channel, root: root.id };
	});
	await expect(page.getByText('Budget discussion', { exact: true })).toBeVisible();
	await expect(page.getByText('Initial review', { exact: true })).toHaveCount(0);
	await page.getByRole('button', { name: '2 replies', exact: true }).click();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	await expect(thread.getByRole('heading', { name: 'Thread', exact: true })).toBeFocused();
	await expect(thread.getByText('Initial review', { exact: true })).toBeVisible();
	await expect(thread.getByText('Nested review', { exact: true })).toBeVisible();
	await thread.getByRole('button', { name: 'Follow thread', exact: true }).click();
	await expect(thread.getByRole('button', { name: 'Unfollow thread', exact: true })).toBeVisible();
	await page.getByRole('button', { name: 'Followed threads', exact: true }).click();
	const followed = page.getByRole('region', { name: 'Followed threads', exact: true });
	await expect(followed.getByText('Budget discussion', { exact: true })).toBeVisible();
	await followed.getByRole('button', { name: 'Open thread in Threads: Budget discussion' }).click();
	await expect(thread.getByText('Nested review', { exact: true })).toBeVisible();
	await thread.getByRole('textbox', { name: 'Message', exact: true }).fill('Thread response');
	await thread.getByRole('button', { name: 'Send message', exact: true }).click();
	await expect(thread.getByText('Thread response', { exact: true })).toBeVisible();
	const peer = await page.context().newPage();
	await peer.goto(page.url().replace('name=Ada', 'name=Bob'));
	await peer.locator('teams-app').evaluate((element) => {
		(element as TeamsApp).userId = 'bob-thread-peer';
	});
	await expect
		.poll(() =>
			peer
				.locator('teams-app')
				.evaluate((element) => (element as TeamsApp).client?.getState().user.id),
		)
		.toBe('bob-thread-peer');
	await expect
		.poll(
			() =>
				peer
					.locator('teams-app')
					.evaluate((element) =>
						(element as TeamsApp).client
							?.getState()
							.channels.some((channel) => channel.name === 'Threads'),
					),
			{ timeout: 15_000 },
		)
		.toBe(true);
	await peer.locator('teams-app').evaluate((element, ids) => {
		const client = (element as TeamsApp).client!;
		client.select(ids.channel);
		client.workspace.chat.post(ids.channel, { text: 'Peer review', replyTo: ids.root });
	}, ids);
	await expect(thread.getByText('Peer review', { exact: true })).toBeVisible();
	await page.getByRole('button', { name: 'Followed threads', exact: true }).click();
	await expect(followed.getByText(/4 replies/)).toBeVisible();
	await peer.locator('teams-app').evaluate((element, ids) => {
		(element as TeamsApp).client!.workspace.chat.post(ids.channel, {
			text: 'Unread peer update',
			replyTo: ids.root,
		});
	}, ids);
	await expect(followed.getByText('1 unread', { exact: true })).toBeVisible();
	await expect(followed.getByText(/5 replies/)).toBeVisible();
	await followed.getByRole('button', { name: 'Mark as read', exact: true }).click();
	await followed.getByRole('button', { name: 'Mark as unread', exact: true }).click();
	await expect(followed.getByText('1 unread', { exact: true })).toBeVisible();
	await followed.getByRole('checkbox', { name: 'Unread only', exact: true }).check();
	await page.reload();
	await expect(page.getByRole('button', { name: 'Followed threads', exact: true })).toBeVisible();
	await page.getByRole('button', { name: 'Followed threads', exact: true }).click();
	await expect(followed.getByText('1 unread', { exact: true })).toBeVisible();
	await followed.getByRole('button', { name: 'Open thread in Threads: Budget discussion' }).click();
	await expect(thread.getByRole('button', { name: 'Unfollow thread', exact: true })).toBeVisible();
	await page.getByRole('button', { name: 'Followed threads', exact: true }).click();
	await followed.getByRole('checkbox', { name: 'Unread only', exact: true }).check();
	await expect(followed.getByText('No unread followed threads.', { exact: true })).toBeVisible();
	await followed.getByRole('checkbox', { name: 'Unread only', exact: true }).uncheck();
	await followed.getByRole('button', { name: 'Open thread in Threads: Budget discussion' }).click();
	await page.screenshot({ path: test.info().outputPath('channel-thread.png') });
	await page.setViewportSize({ width: 800, height: 800 });
	await expect(page.locator('.conversation-main')).toBeHidden();
	await expect(thread.getByRole('textbox', { name: 'Message', exact: true })).toBeVisible();
	expect(
		await peer
			.locator('teams-app')
			.evaluate((element) => (element as TeamsApp).client!.getState().thread),
	).toBeNull();
	await page
		.locator('teams-app')
		.evaluate((element, root) => (element as TeamsApp).client!.deleteMessage(root), ids.root);
	await expect(thread.getByText('This message was deleted', { exact: true }).first()).toBeVisible();
	await expect(thread.getByText('Peer review', { exact: true })).toBeVisible();
	await thread.getByRole('button', { name: 'Close thread', exact: true }).click();
	await expect(thread).toHaveCount(0);
	await expect(page.getByRole('button', { name: '5 replies', exact: true })).toBeVisible();
	await expect(page.getByRole('button', { name: '5 replies', exact: true })).toBeFocused();
	await page.getByRole('searchbox', { name: 'Search messages', exact: true }).fill('Peer review');
	await page.getByRole('list', { name: 'Search results' }).getByRole('button').click();
	await expect(thread.getByText('Peer review', { exact: true })).toBeVisible();
	const matchedReply = thread.locator('[data-message-id]', { hasText: 'Peer review' });
	await expect(matchedReply).toBeFocused();
	await expect(matchedReply).toHaveAttribute('data-highlight', 'true');
	await thread.getByRole('button', { name: 'Unfollow thread', exact: true }).click();
	await page.getByRole('button', { name: 'More', exact: true }).click();
	await page
		.getByRole('dialog', { name: 'More apps' })
		.getByRole('button', { name: 'Followed threads', exact: true })
		.click();
	await expect(
		followed.getByText('No followed threads yet. Open a thread and choose Follow thread.'),
	).toBeVisible();
	await peer.close();
});
test('Escape closes a focused thread and returns focus to the post without losing its draft', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=thread-escape-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Release planning');
	await composer.press('Enter');
	const post = page.locator('[data-message-id]', { hasText: 'Release planning' });
	await post.hover();
	await post.getByRole('button', { name: 'Reply', exact: true }).click();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const draft = thread.getByRole('textbox', { name: 'Message', exact: true });
	await draft.fill('First reply');
	await draft.press('Enter');
	await expect(thread.getByText('First reply', { exact: true })).toBeVisible();
	await thread.getByRole('button', { name: 'Close thread', exact: true }).click();
	const reply = page.getByRole('button', { name: '1 reply', exact: true });
	await reply.click();
	await draft.pressSequentially('@');
	const suggestions = thread.getByRole('listbox');
	await expect(suggestions).toBeVisible();
	await draft.press('Escape');
	await expect(suggestions).toHaveCount(0);
	await expect(thread).toBeVisible();
	await draft.fill('Unsent reply');
	await draft.dispatchEvent('keydown', {
		key: 'Escape',
		bubbles: true,
		composed: true,
		isComposing: true,
	});
	await expect(thread).toBeVisible();
	await draft.press('Escape');
	await expect(thread).toHaveCount(0);
	await expect(reply).toBeFocused();
	await reply.press('Enter');
	await expect(draft).toHaveValue('Unsent reply');
});

test('search opens a different channel and focuses the matching post', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=search-post-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Delivery plan for Friday');
	await composer.press('Enter');
	await expect(page.getByText('Delivery plan for Friday', { exact: true })).toBeVisible();

	await page.getByRole('button', { name: 'Add channel', exact: true }).click();
	await page.getByRole('textbox', { name: 'Channel name', exact: true }).fill('Design');
	await page.getByRole('button', { name: 'Create', exact: true }).click();
	await expect(page.getByRole('heading', { name: '# Design', exact: true })).toBeVisible();

	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	await search.fill('Delivery plan');
	await page.getByRole('list', { name: 'Search results' }).getByRole('button').click();
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const match = thread.locator('[data-message-id]', { hasText: 'Delivery plan for Friday' });
	await expect(match).toBeFocused();
	await expect(match).toHaveAttribute('data-highlight', 'true');
	await expect(search).toHaveValue('');
});

test('identifies followed file-only threads by their attachment name', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=followed-files-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		const channel = client.getState().selectedChannelId;
		for (const name of ['Budget.xlsx', 'Forecast.xlsx']) {
			const post = client.workspace.chat.post(channel, {
				text: '',
				attachments: [{ name, kind: 'xlsx' }],
			})!;
			client.followThread(channel, post.id, true);
			client.workspace.chat.post(channel, { text: `Review ${name}`, replyTo: post.id });
		}
	});
	await page.getByRole('button', { name: 'Followed threads', exact: true }).click();
	const followed = page.getByRole('region', { name: 'Followed threads', exact: true });
	await expect(followed.getByText('Budget.xlsx', { exact: true })).toBeVisible();
	for (const name of ['Budget.xlsx', 'Forecast.xlsx']) {
		const row = followed.getByRole('listitem').filter({ hasText: name });
		for (const action of [
			row.getByRole('button', { name: /^Mark as (?:un)?read$/ }),
			row.getByRole('button', { name: 'Unfollow thread', exact: true }),
		]) {
			await action.focus();
			await expect(action).toBeFocused();
			await expect(action).toHaveAccessibleDescription(`# General ${name}`);
		}
	}
	await followed
		.getByRole('button', { name: 'Open thread in General: Forecast.xlsx', exact: true })
		.click();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	await expect(thread.getByText('Review Forecast.xlsx', { exact: true })).toBeVisible();
	await expect(thread.getByText('Review Budget.xlsx', { exact: true })).toHaveCount(0);
});

test('selects a particular search result with Arrow keys and Enter', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=search-keys-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Delivery plan for Friday');
	await composer.press('Enter');
	await composer.fill('Delivery plan for Monday');
	await composer.press('Enter');
	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	await search.fill('Delivery plan');
	const hits = page.getByRole('button', { name: /delivery plan for/i });
	await expect(hits).toHaveCount(2);
	await search.press('ArrowDown');
	await expect(hits.first()).toBeFocused();
	await page.keyboard.press('ArrowUp');
	await expect(search).toBeFocused();
	await page.keyboard.press('ArrowDown');
	await page.keyboard.press('ArrowDown');
	await expect(hits.nth(1)).toBeFocused();
	const selected = (await hits.nth(1).innerText()).match(
		/Delivery plan for (?:Friday|Monday)/,
	)?.[0];
	expect(selected).toBeDefined();
	await page.keyboard.press('Enter');
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const match = thread.locator('[data-message-id]', { hasText: selected! });
	await expect(match).toBeFocused();
	await expect(match).toHaveAttribute('data-highlight', 'true');
	await expect(search).toHaveValue('');
});

test('incoming messages do not retarget the focused search result', async ({ page, context }) => {
	const room = `search-live-focus-${Date.now()}`;
	await page.goto(`/?local=1&name=Ada&room=${room}`);
	const peer = await context.newPage();
	await peer.goto(`/?local=1&name=Bob&room=${room}`);
	const composer = peer.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Delivery plan for Friday');
	await composer.press('Enter');

	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	const results = page.getByRole('list', { name: 'Search results', exact: true });
	const friday = results.getByRole('button', { name: /Delivery plan for Friday/u });
	await search.fill('Delivery plan');
	await expect(friday).toBeVisible();
	await search.press('ArrowDown');
	await expect(friday).toBeFocused();

	await composer.fill('Delivery plan for Monday');
	await composer.press('Enter');
	await expect(results.getByRole('button').first()).toContainText('Delivery plan for Monday');
	await expect(friday).toBeFocused();
	await page.keyboard.press('Enter');

	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const message = thread.locator('[data-message-id]', { hasText: 'Delivery plan for Friday' });
	await expect(message).toBeFocused();
	await expect(search).toHaveValue('');
});

test('finds a shared filename and opens its owning reply from the keyboard', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=search-attachments-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	const replyId = await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		const channel = client.getState().selectedChannelId;
		const post = client.workspace.chat.post(channel, { text: 'Delivery discussion' })!;
		return client.workspace.chat.post(channel, {
			text: '',
			replyTo: post.id,
			attachments: [
				{ name: 'Readme.docx', kind: 'docx' },
				{ name: 'Quarterly-Budget.xlsx', kind: 'xlsx' },
			],
		})!.id;
	});

	await page.getByRole('button', { name: 'Add channel', exact: true }).click();
	await page.getByRole('textbox', { name: 'Channel name', exact: true }).fill('Design');
	await page.getByRole('button', { name: 'Create', exact: true }).click();
	await expect(page.getByRole('heading', { name: '# Design', exact: true })).toBeVisible();

	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	await search.fill('QUARTERLY-BUDGET');
	const hit = page
		.getByRole('list', { name: 'Search results' })
		.getByRole('button', { name: /Quarterly-Budget\.xlsx/ });
	await expect(hit).toHaveCount(1);
	await expect(hit.getByText('Readme.docx', { exact: true })).toHaveCount(0);
	await search.press('ArrowDown');
	await expect(hit).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const reply = thread.locator(`[data-message-id="${replyId}"]`);
	await expect(reply).toBeFocused();
	await expect(reply).toContainText('Quarterly-Budget.xlsx');
	await expect(search).toHaveValue('');
});

test('keeps focus in Followed threads when a keyboard action removes a row', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=followed-focus-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		const channel = client.getState().selectedChannelId;
		const post = client.workspace.chat.post(channel, { text: 'Review this plan' })!;
		client.followThread(channel, post.id, true);
	});
	await page.getByRole('button', { name: 'Followed threads', exact: true }).click();
	const followed = page.getByRole('region', { name: 'Followed threads', exact: true });
	const title = followed.getByRole('heading', { name: 'Followed threads', exact: true });
	const filter = followed.getByRole('checkbox', { name: 'Unread only', exact: true });
	await followed.getByRole('button', { name: 'Mark as unread', exact: true }).press('Enter');
	await filter.check();
	await followed.getByRole('button', { name: 'Mark as read', exact: true }).press('Enter');
	await expect(followed.getByText('No unread followed threads.', { exact: true })).toBeVisible();
	await expect(title).toBeFocused();

	await filter.uncheck();
	await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		const channel = client.getState().selectedChannelId;
		const post = client.workspace.chat.post(channel, { text: 'Keep this thread' })!;
		client.followThread(channel, post.id, true);
	});
	await followed
		.getByRole('listitem')
		.filter({ hasText: 'Review this plan' })
		.getByRole('button', { name: 'Unfollow thread', exact: true })
		.press('Enter');
	await expect(
		followed.getByRole('button', { name: 'Open thread in General: Keep this thread' }),
	).toBeFocused();

	await followed.getByRole('button', { name: 'Unfollow thread', exact: true }).press('Enter');
	await expect(followed.getByRole('button', { name: /^Open thread/u })).toHaveCount(0);
	await expect(title).toBeFocused();
});

test('Escape closes the reply emoji picker without closing the thread or changing the draft', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=thread-emoji-escape-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Synthetic release update');
	await composer.press('Enter');
	const post = page.getByRole('article').filter({ hasText: 'Synthetic release update' });
	await post.focus();
	await post.getByRole('button', { name: 'Reply', exact: true }).press('Enter');

	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const draft = thread.getByRole('textbox', { name: 'Message', exact: true });
	const launcher = thread.getByRole('button', { name: 'Emoji', exact: true });
	const menu = thread.getByRole('menu');
	const smile = menu.getByRole('menuitem', { name: '😀', exact: true });
	await draft.fill('Unsent reply');
	await launcher.press('Enter');
	await expect(launcher).toHaveAttribute('aria-expanded', 'true');
	await page.keyboard.press('Tab');
	await expect(smile).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(menu).toHaveCount(0);
	await expect(thread).toBeVisible();
	await expect(launcher).toBeFocused();
	await expect(launcher).toHaveAttribute('aria-expanded', 'false');
	await expect(draft).toHaveValue('Unsent reply');

	await launcher.press('Enter');
	await page.keyboard.press('Tab');
	await expect(smile).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(menu).toHaveCount(0);
	await expect(draft).toBeFocused();
	await expect(draft).toHaveValue('Unsent reply😀');
});
