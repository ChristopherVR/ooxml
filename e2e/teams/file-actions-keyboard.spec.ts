import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('keeps keyboard focus in Shared file actions during and after a pending transfer', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=keyboard-file-actions-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	await page.locator('teams-app').evaluate((element) => {
		const app = element as TeamsApp;
		app.client!.workspace.chat.post(app.client!.getState().selectedChannelId, {
			text: 'Review budget',
			attachments: [
				{ name: 'Budget.xlsx', kind: 'xlsx', url: `${location.origin}/content/Budget.xlsx` },
			],
		});
		let deny: () => void;
		const pending = new Promise<void>((_resolve, reject) => {
			deny = () => reject(new Error('Clipboard access denied'));
		});
		document.addEventListener('deny-test-clipboard', () => deny(), { once: true });
		Object.defineProperty(navigator, 'clipboard', {
			configurable: true,
			value: { writeText: () => pending },
		});
	});

	await page.getByRole('tab', { name: 'Shared', exact: true }).click();
	const more = page.getByRole('button', { name: 'More actions for Budget.xlsx', exact: true });
	await more.press('Enter');
	const actions = page.locator('teams-file-actions').filter({ has: more });
	const copy = actions.getByRole('button', { name: 'Copy link', exact: true });
	await copy.press('Enter');
	await expect(actions.getByRole('status')).toHaveText('Preparing file…');
	await expect(copy).toBeDisabled();
	await expect(copy).toBeFocused();

	await page.keyboard.press('Tab');
	await expect(actions.getByRole('button', { name: 'Pin as tab', exact: true })).toBeFocused();
	await page.keyboard.press('Tab');
	await expect(actions.getByRole('button', { name: 'Cancel', exact: true })).toBeFocused();
	await page.evaluate(() => document.dispatchEvent(new Event('deny-test-clipboard')));
	await expect(copy).toBeEnabled();
	await expect(copy).toBeFocused();

	const link = actions.getByRole('textbox', { name: 'File link', exact: true });
	await expect(link).toHaveValue(`${new URL(page.url()).origin}/content/Budget.xlsx`);
	await page.keyboard.press('Tab');
	await page.keyboard.press('Tab');
	await expect(link).toBeFocused();
});

test('returns focus to the Shared file after closing its preview', async ({ page }) => {
	await page.route('**/content/*.txt', (route) => route.fulfill({ body: 'Review notes' }));
	await page.goto('/?local=1&name=Ada&room=shared-preview-focus-' + Date.now());
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.locator('teams-app').evaluate((element) => {
		const app = element as TeamsApp;
		const client = app.client!;
		client.workspace.chat.post(client.getState().selectedChannelId, {
			text: 'Review notes',
			attachments: [
				{ name: 'Other.txt', kind: 'other', url: location.origin + '/content/Other.txt' },
				{ name: 'Budget.txt', kind: 'other', url: location.origin + '/content/Budget.txt' },
			],
		});
	});
	await page.getByRole('tab', { name: 'Shared', exact: true }).click();
	const opener = page.getByRole('button', { name: 'Open Budget.txt', exact: true });
	await opener.press('Enter');
	await expect(page.getByRole('heading', { name: 'Budget.txt', exact: true })).toBeFocused();
	await page.getByRole('button', { name: 'Close preview', exact: true }).press('Enter');
	await expect(opener).toBeFocused();
	await expect(page.getByRole('button', { name: 'Open Other.txt', exact: true })).not.toBeFocused();
});
