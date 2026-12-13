import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('pins a message for everyone and shows richer presence with a status message', async ({
	browser,
}) => {
	const room = `pins-presence-${Date.now()}`;
	const context = await browser.newContext();
	const ada = await context.newPage();
	const bob = await context.newPage();
	for (const [page, name] of [
		[ada, 'Ada'],
		[bob, 'Bob'],
	] as const) {
		await page.goto(`/?local=1&name=${name}&room=${room}`);
		await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
			timeout: 15_000,
		});
	}
	await ada.getByRole('textbox', { name: 'Message', exact: true }).fill('Deploy window is Friday');
	await ada.getByRole('button', { name: 'Send message', exact: true }).click();
	const row = ada.locator('office-ui-chat-list .msg', { hasText: 'Deploy window is Friday' });
	await row.hover();
	await row.getByRole('button', { name: 'Pin', exact: true }).click();
	await expect(ada.locator('teams-pinned-bar')).toContainText('Deploy window is Friday');
	await expect(bob.locator('teams-pinned-bar')).toContainText('Deploy window is Friday');
	await expect(bob.locator('teams-pinned-bar')).toContainText('1 pinned');
	await bob.screenshot({ path: test.info().outputPath('pinned-bar.png') });
	const pins = bob.getByRole('region', { name: 'Pinned messages' });
	const count = pins.getByRole('button', { name: '1 pinned' });
	const list = pins.getByRole('list');
	await expect(count).not.toHaveAttribute('aria-controls');
	await count.press('Enter');
	await expect(count).toHaveAttribute('aria-expanded', 'true');
	await expect(count).toHaveAttribute('aria-controls', 'pins');
	await expect(list).toHaveAttribute('id', 'pins');
	await list.getByRole('button', { name: /^Ada Deploy window is Friday/u }).press('Escape');
	await expect(count).toBeFocused();
	await expect(count).toHaveAttribute('aria-expanded', 'false');
	await expect(list).toHaveCount(0);
	await count.press('Enter');
	await list.getByRole('button', { name: /Unpin message from Ada/u }).press('Enter');
	await expect(ada.locator('teams-pinned-bar')).toHaveCount(0);

	await ada.getByRole('button', { name: 'Profile for Ada', exact: true }).click();
	const profile = ada.getByRole('dialog', { name: 'Your profile', exact: true });
	await profile.getByRole('combobox', { name: 'Reset status after' }).selectOption('1h');
	await profile.getByRole('combobox', { name: 'Availability', exact: true }).selectOption('dnd');
	const statusMessage = profile.getByRole('textbox', { name: 'Status message' });
	await statusMessage.fill('Design');
	const allowed = await statusMessage.evaluate((field) =>
		field.dispatchEvent(
			new KeyboardEvent('keydown', {
				key: 'Enter',
				isComposing: true,
				bubbles: true,
				cancelable: true,
				composed: true,
			}),
		),
	);
	expect(allowed).toBe(true);
	await expect(statusMessage).toHaveValue('Design');
	await expect(profile.getByText('Design', { exact: true })).toHaveCount(0);
	await statusMessage.fill('Design confirmed');
	await profile.getByRole('button', { name: 'Save message', exact: true }).click();
	await expect(profile.getByText('Design confirmed', { exact: true })).toBeVisible();
	await statusMessage.fill('In a design review');
	await statusMessage.press('Enter');
	await expect(profile.getByText('In a design review').first()).toBeVisible();
	await expect(profile).toContainText('Until');
	await expect
		.poll(() =>
			bob.locator('teams-app').evaluate((element) => {
				const person = (element as TeamsApp)
					.client!.getState()
					.people.find((p) => !p.self && p.name === 'Ada');
				return person ? `${person.availability}|${person.statusMessage}` : '';
			}),
		)
		.toBe('dnd|In a design review');
	await context.close();
});

test('profile lets the input method dismiss a composition without closing the status editor', async ({
	browser,
}) => {
	const context = await browser.newContext();
	try {
		const page = await context.newPage();
		await page.goto('/?local=1&name=Ada&room=profile-status-ime-escape');
		await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
		const opener = page.getByRole('button', { name: 'Profile for Ada', exact: true });
		await opener.press('Enter');
		const profile = page.getByRole('dialog', { name: 'Your profile', exact: true });
		const input = profile.getByRole('textbox', { name: 'Status message' });
		await input.fill('Review draft');

		const allowed = await input.evaluate((field) =>
			field.dispatchEvent(
				new KeyboardEvent('keydown', {
					key: 'Escape',
					isComposing: true,
					bubbles: true,
					cancelable: true,
					composed: true,
				}),
			),
		);
		expect(allowed).toBe(true);
		await expect(profile).toBeVisible();
		await expect(input).toBeFocused();
		await expect(input).toHaveValue('Review draft');

		await input.press('Escape');
		await expect(profile).toBeHidden();
		await expect(opener).toBeFocused();
	} finally {
		await context.close();
	}
});
test('distinguishes unpin buttons for posts written by the same person', async ({ page }) => {
	await page.goto('/?local=1&name=Ada&room=pin-unpin-preview-labels');
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		const channel = client.getState().selectedChannelId;
		const text = client.workspace.chat.post(channel, { text: 'Review delivery dates' })!;
		const file = client.workspace.chat.post(channel, {
			text: '',
			attachments: [
				{ name: 'Blueprint.pdf', kind: 'other', url: location.origin + '/Blueprint.pdf' },
			],
		})!;
		client.pinMessage(text.id);
		client.pinMessage(file.id);
	});
	const pins = page.getByRole('region', { name: 'Pinned messages', exact: true });
	await pins.getByRole('button', { name: '2 pinned', exact: true }).press('Enter');
	const list = pins.getByRole('list');
	const text = list.getByRole('button', {
		name: 'Unpin message from Ada: Review delivery dates',
		exact: true,
	});
	const file = list.getByRole('button', {
		name: 'Unpin message from Ada: Blueprint.pdf',
		exact: true,
	});
	await expect(text).toBeVisible();
	await expect(file).toBeVisible();
	await file.press('Enter');
	await expect(file).toHaveCount(0);
	await expect(text).toBeVisible();
	await expect(pins.getByRole('button', { name: '1 pinned', exact: true })).toBeVisible();
});
test('uses the configured touch target for the pinned message jump button', async ({ browser }) => {
	const context = await browser.newContext({
		hasTouch: true,
		viewport: { width: 390, height: 844 },
	});
	try {
		const page = await context.newPage();
		await page.goto(`/?local=1&name=Ada&room=pinned-touch-${Date.now()}`);
		await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
		expect(await page.evaluate(() => matchMedia('(pointer: coarse)').matches)).toBe(true);
		await page.locator('teams-app').evaluate((element) => {
			const app = element as TeamsApp;
			app.style.setProperty('--office-touch-target', '72px');
			const client = app.client!;
			const channel = client.getState().selectedChannelId;
			const message = client.workspace.chat.post(channel, { text: 'Deployment update' })!;
			client.pinMessage(message.id);
		});
		const bar = page.getByRole('region', { name: 'Pinned messages', exact: true });
		const count = bar.getByRole('button', { name: '1 pinned', exact: true });
		await count.tap();
		const jump = bar.getByRole('list').getByRole('button', { name: /^Ada Deployment update/u });
		expect((await count.boundingBox())?.height).toBeGreaterThanOrEqual(72);
		expect((await jump.boundingBox())?.height).toBeGreaterThanOrEqual(72);
	} finally {
		await context.close();
	}
});
