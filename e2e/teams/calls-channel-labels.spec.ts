import { expect, test } from '@playwright/test';
import { callRoomId } from '../../src/core/teams/view';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('Calls distinguishes channel actions for keyboard and assistive technology', async ({
	page,
	context,
}) => {
	await page.addInitScript(() => {
		Object.defineProperty(navigator, 'mediaDevices', {
			configurable: true,
			value: { getUserMedia: async () => new MediaStream() },
		});
	});
	const room = `calls-channel-labels-${Date.now()}`;
	await page.goto(`/?local=1&name=Ada&room=${room}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const app = page.locator('teams-app');
	await app.evaluate((element) => (element as TeamsApp).client!.createChannel('Design'));
	await expect(page.getByRole('heading', { name: '# Design', exact: true })).toBeVisible();
	const designId = await app.evaluate(
		(element) => (element as TeamsApp).client!.getState().selectedChannelId,
	);

	const bar = page.getByRole('navigation', { name: 'App bar', exact: true });
	await bar.getByRole('button', { name: 'Calls', exact: true }).press('Enter');
	await expect(page.getByRole('button', { name: 'Meet now # General', exact: true })).toHaveText(
		'Meet now',
	);
	await expect(page.getByRole('button', { name: 'Meet now # Design', exact: true })).toHaveText(
		'Meet now',
	);

	const peer = await context.newPage();
	await peer.goto(`/?local=1&name=Bob&room=${room}`);
	await expect(peer.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await peer.locator('teams-app').evaluate(
		(element, callRoom) => {
			(element as TeamsApp).client!.workspace.session.updatePresence({ callRoom });
		},
		callRoomId(room, designId),
	);
	const joinDesign = page.getByRole('button', { name: 'Join # Design', exact: true });
	await expect(joinDesign).toHaveText('Join');
	await joinDesign.press('Enter');
	await expect(page.locator('office-ui-prejoin')).toHaveAttribute('heading', '# Design');
	await expect(page.getByRole('button', { name: 'Join now', exact: true })).toBeVisible();
});
