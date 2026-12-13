import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('opens settings from the more menu and changes synchronized status in the profile card', async ({
	page,
	context,
}) => {
	const room = `shell-${Date.now()}`;
	await page.goto(`/?local=1&name=Ada&room=${room}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	const more = page.getByRole('button', { name: 'Settings and more', exact: true });
	await more.focus();
	await more.press('ArrowDown');
	const settings = page.getByRole('menuitem', { name: 'Settings', exact: true });
	await expect(settings).toBeFocused();
	await settings.press('Escape');
	await expect(more).toBeFocused();
	await more.press('Enter');
	await settings.press('Enter');
	await expect(page.getByRole('dialog', { name: 'Settings', exact: true })).toBeVisible();
	await page.getByRole('button', { name: 'Close settings', exact: true }).click();
	const peer = await context.newPage();
	await peer.goto(`/?local=1&name=Bob&room=${room}`);
	await expect(peer.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	await page.getByRole('button', { name: 'Profile for Ada', exact: true }).click();
	const profile = page.getByRole('dialog', { name: 'Your profile', exact: true });
	const availability = profile.getByRole('combobox', { name: 'Availability', exact: true });
	await expect(availability).toBeFocused();
	await availability.selectOption('busy');
	await expect(availability).toHaveValue('busy');
	await expect
		.poll(() =>
			peer
				.locator('teams-app')
				.evaluate(
					(element) =>
						(element as TeamsApp)
							.client!.getState()
							.people.find((person) => !person.self && person.name === 'Ada')?.availability,
				),
		)
		.toBe('busy');
	await page.screenshot({ path: test.info().outputPath('profile-status.png') });
	await availability.press('Escape');
	await expect(profile).not.toBeVisible();
	await expect(page.getByRole('button', { name: 'Profile for Ada', exact: true })).toBeFocused();
	await page.setViewportSize({ width: 390, height: 844 });
	await page.getByRole('button', { name: 'Profile for Ada', exact: true }).click();
	const bounds = await profile.boundingBox();
	expect(bounds!.x).toBeGreaterThanOrEqual(0);
	expect(bounds!.x + bounds!.width).toBeLessThanOrEqual(390);
	await profile.getByRole('combobox', { name: 'Availability', exact: true }).selectOption('away');
	await expect
		.poll(() =>
			peer
				.locator('teams-app')
				.evaluate(
					(element) =>
						(element as TeamsApp)
							.client!.getState()
							.people.find((person) => !person.self && person.name === 'Ada')?.availability,
				),
		)
		.toBe('away');
	await page.screenshot({ path: test.info().outputPath('profile-mobile.png') });
	await peer.close();
});

test('opens global message search with the Teams web shortcut without losing a draft', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=search-shortcut-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Quarterly forecast');
	await page.getByRole('button', { name: 'Send message', exact: true }).click();
	await expect(page.getByText('Quarterly forecast', { exact: true })).toBeVisible();
	await composer.fill('Unsent note');
	await composer.press('Control+Alt+e');
	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	await expect(search).toBeFocused();
	await search.fill('Quarterly forecast');
	await expect(
		page
			.getByRole('list', { name: 'Search results' })
			.getByText('Quarterly forecast', { exact: true }),
	).toBeVisible();
	await expect(composer).toHaveValue('Unsent note');

	await page.getByRole('button', { name: 'Settings and more', exact: true }).click();
	await page.getByRole('menuitem', { name: 'Settings', exact: true }).click();
	const close = page.getByRole('button', { name: 'Close settings', exact: true });
	await close.focus();
	await close.press('Control+Alt+e');
	await expect(close).toBeFocused();
	await expect(search).not.toBeFocused();
});

test('Escape clears workspace search and returns focus without changing a draft', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=search-escape-${Date.now()}`);
	const general = page.getByRole('heading', { name: '# General', exact: true });
	await expect(general).toBeVisible();
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Release review notes');
	await page.getByRole('button', { name: 'Send message', exact: true }).click();
	await expect(page.getByText('Release review notes', { exact: true })).toBeVisible();
	await composer.fill('Keep this draft');
	await composer.press('Control+Alt+e');

	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	const results = page.getByRole('list', { name: 'Search results', exact: true });
	await expect(search).toBeFocused();
	await search.fill('Release review');
	const hit = results.getByRole('button', { name: /Release review notes/u });
	await expect(hit).toBeVisible();
	await search.press('ArrowDown');
	await expect(hit).toBeFocused();
	await hit.press('Escape');
	await expect(results).toHaveCount(0);
	await expect(search).toHaveValue('');
	await expect(search).toBeFocused();
	await expect(general).toBeVisible();
	await expect(page.getByRole('complementary', { name: 'Thread', exact: true })).toHaveCount(0);
	await expect(composer).toHaveValue('Keep this draft');

	await search.fill('an unrelated query');
	await expect(results.getByText('No results', { exact: true })).toBeVisible();
	await search.dispatchEvent('keydown', { key: 'Escape', isComposing: true });
	await expect(search).toHaveValue('an unrelated query');
	await expect(results).toBeVisible();
	await search.press('Escape');
	await expect(results).toHaveCount(0);
	await expect(search).toHaveValue('');
	await expect(search).toBeFocused();
	await expect(composer).toHaveValue('Keep this draft');
});

test('the Teams web composer shortcut focuses the visible conversation or thread draft', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=compose-shortcut-${Date.now()}`);
	const general = page.getByRole('heading', { name: '# General', exact: true });
	await expect(general).toBeVisible();
	const compose = page.getByRole('textbox', { name: 'Message', exact: true });
	const more = page.getByRole('button', { name: 'Settings and more', exact: true });
	await compose.fill('Synthetic discussion');
	await page.getByRole('button', { name: 'Send message', exact: true }).click();
	await expect(page.getByText('Synthetic discussion', { exact: true })).toBeVisible();

	await compose.fill('Unsent channel draft');
	await more.press('Alt+Shift+r');
	await expect(compose).toBeFocused();
	await expect(compose).toHaveValue('Unsent channel draft');
	await expect(compose).toHaveAttribute('aria-keyshortcuts', 'Alt+Shift+R');

	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	await search.fill('Synthetic discussion');
	await search.press('Alt+Shift+r');
	await expect(search).toBeFocused();
	await expect(search).toHaveValue('Synthetic discussion');
	await search.press('Escape');

	await page.getByText('Synthetic discussion', { exact: true }).hover();
	await page.getByRole('button', { name: 'Reply', exact: true }).click();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const reply = thread.getByRole('textbox', { name: 'Message', exact: true });
	await reply.fill('Unsent thread draft');
	await thread.getByRole('button', { name: 'Close thread', exact: true }).press('Alt+Shift+r');
	await expect(reply).toBeFocused();
	await expect(reply).toHaveValue('Unsent thread draft');
	await expect(reply).toHaveAttribute('aria-keyshortcuts', 'Alt+Shift+R');

	await more.click();
	await page.getByRole('menuitem', { name: 'Settings', exact: true }).click();
	const close = page.getByRole('button', { name: 'Close settings', exact: true });
	await close.press('Alt+Shift+r');
	await expect(close).toBeFocused();
	await expect(reply).toBeHidden();
});

test('reads channel and thread messages with F6 and arrow keys', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=message-keys-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	const send = page.getByRole('button', { name: 'Send message', exact: true });
	await composer.fill('Earlier channel message');
	await send.click();
	await composer.fill('Latest channel message');
	await send.click();
	const earlier = page.getByRole('article').filter({ hasText: 'Earlier channel message' });
	const latest = page.getByRole('article').filter({ hasText: 'Latest channel message' });
	await expect(latest).toBeVisible();
	await composer.fill('Keep this draft');
	await composer.press('Shift+F6');
	await expect(latest).toBeFocused();
	await latest.press('ArrowUp');
	await expect(earlier).toBeFocused();
	await earlier.press('ArrowDown');
	await expect(latest).toBeFocused();
	await latest.press('ArrowDown');
	await expect(latest).toBeFocused();
	await latest.press('Shift+ArrowUp');
	await expect(latest).toBeFocused();
	await expect(composer).toHaveValue('Keep this draft');
	await latest.hover();
	const reaction = latest.getByRole('button', { name: /^React / }).first();
	await reaction.focus();
	await reaction.press('ArrowUp');
	await expect(reaction).toBeFocused();

	await earlier.hover();
	await earlier.getByRole('button', { name: 'Reply', exact: true }).click();
	const thread = page.getByRole('complementary', { name: 'Thread', exact: true });
	const reply = thread.getByRole('textbox', { name: 'Message', exact: true });
	await reply.fill('Synthetic thread reply');
	await thread.getByRole('button', { name: 'Send message', exact: true }).click();
	const threadReply = thread.getByRole('article').filter({ hasText: 'Synthetic thread reply' });
	const threadRoot = thread.getByRole('article').filter({
		has: page.locator('.text').filter({ hasText: /^Earlier channel message$/ }),
	});
	await expect(threadReply).toBeVisible();
	await reply.press('Shift+F6');
	await expect(threadReply).toBeFocused();
	await threadReply.press('ArrowUp');
	await expect(threadRoot).toBeFocused();
	await threadRoot.press('ArrowDown');
	await expect(threadReply).toBeFocused();
});

test('highlights the keyboard-focused message and system notice', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=message-focus-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		const channel = client.getState().selectedChannelId;
		if (!channel) throw new Error('Missing synthetic channel');
		client.workspace.chat.post(channel, { text: 'Synthetic system notice', system: true });
	});

	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Synthetic review message');
	await page.getByRole('button', { name: 'Send message', exact: true }).click();
	const message = page.getByRole('article').filter({ hasText: 'Synthetic review message' });
	const notice = page.getByText('Synthetic system notice', { exact: true });
	await expect(message).toBeVisible();
	await expect(notice).toBeVisible();
	await composer.press('Shift+F6');
	await expect(message).toBeFocused();
	await expect(message).toHaveCSS('outline-style', 'solid');

	await message.press('ArrowUp');
	await expect(notice).toBeFocused();
	await expect(message).toHaveCSS('outline-style', 'none');
	await expect(notice).toHaveCSS('outline-style', 'solid');

	await page.emulateMedia({ forcedColors: 'active' });
	await expect(notice).toBeFocused();
	await expect(notice).toHaveCSS('outline-style', 'solid');
	expect(
		await notice.evaluate((element) => parseFloat(getComputedStyle(element).outlineWidth)),
	).toBeGreaterThan(0);
});

test('message search matches composed and decomposed accents and preserves the posted text', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=search-accents-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const posted = 'Cafe\u0301 planning';
	await page.getByRole('textbox', { name: 'Message', exact: true }).fill(posted);
	await page.getByRole('button', { name: 'Send message', exact: true }).click();
	await expect(page.getByText(posted, { exact: true })).toBeVisible();
	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	const results = page.getByRole('list', { name: 'Search results' });
	await search.fill('CAFE');
	await expect(results.getByText('No results', { exact: true })).toBeVisible();
	await search.fill('CAFÉ');
	await expect(results.getByText(posted, { exact: true })).toBeVisible();
});

test('workspace search announces no matching messages without moving keyboard focus', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=search-status-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const composer = page.getByRole('textbox', { name: 'Message', exact: true });
	await composer.fill('Planning handover');
	await page.getByRole('button', { name: 'Send message', exact: true }).click();
	await expect(page.getByText('Planning handover', { exact: true })).toBeVisible();

	const search = page.getByRole('searchbox', { name: 'Search messages', exact: true });
	const status = page.locator('teams-app .search-status[aria-atomic="true"]');
	const results = page.getByRole('list', { name: 'Search results', exact: true });
	await expect(status).toBeEmpty();
	const announcement = await status.elementHandle();
	await search.fill('nothing matches this phrase');
	await expect(status).toHaveText('No results');
	await expect(status).toHaveAttribute('aria-live', 'polite');
	await expect(search).toBeFocused();
	await expect(results.getByText('No results', { exact: true })).toBeVisible();
	await search.fill('Planning');
	await expect(results.getByRole('button', { name: /Planning handover/u })).toBeVisible();
	await expect(status).toBeEmpty();
	await search.fill('nothing matches this phrase');
	await expect(status).toHaveText('No results');
	await expect(search).toBeFocused();
	expect(await announcement?.evaluate((element) => element.isConnected)).toBe(true);
	await announcement?.dispose();
});
