import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('creates standard channels through a dialog with descriptions and cancel restoration', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=create-channel-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	for (const width of [1280, 390]) {
		await page.setViewportSize({ width, height: 844 });
		const open = async () => {
			const back = page.getByRole('button', { name: 'Back to channels', exact: true });
			if (width === 390 && (await back.isVisible())) await back.click();
			await page.getByRole('button', { name: 'Add channel', exact: true }).click();
		};
		await open();
		const dialog = page.getByRole('dialog', { name: 'Create a channel', exact: true });
		const name = dialog.getByRole('textbox', { name: 'Channel name', exact: true });
		await expect(name).toBeFocused();
		await dialog.getByRole('button', { name: 'Create', exact: true }).click();
		await expect(dialog.getByRole('alert')).toHaveText('Enter a channel name.');
		await expect(name).toBeFocused();
		await expect(name).toHaveAttribute('aria-invalid', 'true');
		await expect(name).toHaveAccessibleDescription(/Enter a channel name\./);
		await name.fill('Cancelled');
		await expect(name).not.toHaveAttribute('aria-invalid', 'true');
		await expect(name).not.toHaveAccessibleDescription(/Enter a channel name\./);
		await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
		await expect(dialog).not.toBeVisible();
		await expect(page.getByRole('button', { name: 'Add channel', exact: true })).toBeFocused();
		await open();
		await expect(name).toHaveValue('');
		const channelName = `Planning ${width}`;
		const topic = 'Budget planning\n' + 'a'.repeat(300);
		await name.fill(channelName);
		await dialog.getByRole('textbox', { name: 'Description (optional)', exact: true }).fill(topic);
		await page.screenshot({ path: test.info().outputPath(`create-channel-${width}.png`) });
		await dialog.getByRole('button', { name: 'Create', exact: true }).click();
		await expect(dialog).not.toBeVisible();
		await expect(
			page.getByRole('heading', { name: `# ${channelName}`, exact: true }),
		).toBeFocused();
		expect(
			await page
				.locator('teams-app')
				.evaluate((element) => (element as TeamsApp).client!.getState().channel?.topic),
		).toBe(topic);
	}
	await page.reload();
	await expect(page.getByRole('heading', { name: '# Planning 390', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	expect(
		await page
			.locator('teams-app')
			.evaluate((element) =>
				(element as TeamsApp)
					.client!.getState()
					.channels.some((channel) => channel.name === 'Cancelled'),
			),
	).toBe(false);
});

test('archiving the active channel by keyboard focuses the remaining channel', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=archive-channel-focus-${Date.now()}`);
	const general = page.getByRole('heading', { name: '# General', exact: true });
	await expect(general).toBeVisible();
	for (const width of [1280, 390]) {
		await page.setViewportSize({ width, height: 844 });
		const back = page.getByRole('button', { name: 'Back to channels', exact: true });
		if (width === 390 && (await back.isVisible())) await back.click();
		await page.getByRole('button', { name: 'Add channel', exact: true }).click();
		const dialog = page.getByRole('dialog', { name: 'Create a channel', exact: true });
		const channelName = `Archive me ${width}`;
		await dialog.getByRole('textbox', { name: 'Channel name', exact: true }).fill(channelName);
		await dialog.getByRole('button', { name: 'Create', exact: true }).press('Enter');
		await expect(
			page.getByRole('heading', { name: `# ${channelName}`, exact: true }),
		).toBeVisible();
		await page.getByRole('button', { name: 'Channel options', exact: true }).press('Enter');
		await page.getByRole('menuitem', { name: 'Archive channel', exact: true }).press('Enter');
		await page
			.getByRole('alertdialog')
			.getByRole('button', { name: 'OK', exact: true })
			.press('Enter');
		await expect(general).toBeVisible();
		await expect(general).toBeFocused();
		await expect(page.getByRole('button', { name: channelName, exact: true })).toHaveCount(0);
	}
});
