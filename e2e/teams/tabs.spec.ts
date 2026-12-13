import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('channel website tabs synchronize while selection and open copies stay local', async ({
	page,
	context,
}) => {
	await context.route('https://example.com/project', (route) =>
		route.fulfill({ body: '<p>Local project page</p>', contentType: 'text/html' }),
	);
	const room = `tabs-${Date.now()}`;
	await page.goto(`/?local=1&name=Ada&room=${room}`);
	await page
		.locator('teams-app')
		.evaluate((element) => (element as TeamsApp).client!.createChannel('Project'));
	await expect(page.getByRole('heading', { name: '# Project' })).toBeVisible();
	const peer = await context.newPage();
	await peer.goto(`/?local=1&name=Bob&room=${room}`);
	await peer.locator('teams-app').evaluate((element) => ((element as TeamsApp).userId = 'bob'));
	await peer
		.locator('office-ui-channel-list')
		.getByRole('button', { name: 'Project', exact: true })
		.click();
	await expect(peer.getByRole('heading', { name: '# Project' })).toBeVisible();
	await page.getByRole('button', { name: 'Add tab', exact: true }).click();
	await page.getByRole('button', { name: 'Choose Website', exact: true }).click();
	await page.getByRole('textbox', { name: 'Tab name', exact: true }).fill('Project site');
	await page
		.getByRole('textbox', { name: 'Tab website URL', exact: true })
		.fill('https://example.com/project');
	await page.getByRole('button', { name: 'Save', exact: true }).click();
	await expect(page.getByRole('tab', { name: 'Project site', exact: true })).toHaveAttribute(
		'aria-selected',
		'true',
	);
	await expect(peer.getByRole('tab', { name: 'Project site', exact: true })).toHaveAttribute(
		'aria-selected',
		'false',
	);
	await peer.getByRole('tab', { name: 'Project site', exact: true }).click();
	await expect(peer.locator('iframe')).toHaveAttribute('src', 'https://example.com/project');
	await expect(peer.getByRole('button', { name: 'Tab options', exact: true })).toHaveCount(0);
	await page.getByRole('button', { name: 'Tab options', exact: true }).click();
	await page.getByRole('menuitem', { name: 'Rename tab', exact: true }).click();
	await page.getByRole('alertdialog').getByRole('textbox').fill('Project dashboard');
	await page.getByRole('alertdialog').getByRole('button', { name: 'OK', exact: true }).click();
	await expect(peer.getByRole('tab', { name: 'Project dashboard', exact: true })).toBeVisible();
	await page.getByRole('button', { name: 'Tab options', exact: true }).press('Enter');
	await page.getByRole('menuitem', { name: 'Remove tab', exact: true }).press('Enter');
	await page
		.getByRole('alertdialog')
		.getByRole('button', { name: 'OK', exact: true })
		.press('Enter');
	const posts = page.getByRole('tab', { name: 'Posts', exact: true });
	await expect(posts).toHaveAttribute('aria-selected', 'true');
	await expect(posts).toBeFocused();
	await expect(peer.getByRole('tab', { name: 'Project dashboard', exact: true })).toHaveCount(0);
	await expect(
		peer.getByRole('status').filter({ hasText: 'Your open copy remains here' }),
	).toBeVisible();
	await expect(peer.locator('iframe')).toHaveAttribute('src', 'https://example.com/project');
	await peer.getByRole('button', { name: 'Close preview', exact: true }).click();
	await expect(peer.getByRole('tab', { name: 'Posts', exact: true })).toHaveAttribute(
		'aria-selected',
		'true',
	);
});

test('moves focus across channel tabs without opening them until activation', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=keyboard-tabs-${Date.now()}`);
	await page
		.locator('teams-app')
		.evaluate((element) => (element as TeamsApp).client!.createChannel('Keyboard project'));
	await expect(page.getByRole('heading', { name: '# Keyboard project' })).toBeVisible();
	const tabs = page.getByRole('tablist');
	const posts = tabs.getByRole('tab', { name: 'Posts', exact: true });
	const shared = tabs.getByRole('tab', { name: 'Shared', exact: true });
	const addTab = page.getByRole('button', { name: 'Add tab', exact: true });
	await posts.focus();
	await posts.press('ArrowLeft');
	await expect(shared).toBeFocused();
	await expect(posts).toHaveAttribute('aria-selected', 'true');
	await expect(shared).toHaveAttribute('aria-selected', 'false');
	await shared.press('Home');
	await expect(posts).toBeFocused();
	await posts.press('End');
	await expect(shared).toBeFocused();
	await shared.press('Space');
	await expect(shared).toHaveAttribute('aria-selected', 'true');
	await shared.press('ArrowRight');
	await expect(posts).toBeFocused();
	await expect(shared).toHaveAttribute('aria-selected', 'true');
	await posts.press('Tab');
	await expect(addTab).toBeFocused();
	await addTab.press('Shift+Tab');
	await expect(shared).toBeFocused();
	await expect(tabs.locator('button[tabindex="0"]')).toHaveCount(1);
});
