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
