import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

test('keeps file commands and sortable headings reachable while a long list scrolls', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=file-layout-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		client.workspace.chat.post(client.getState().selectedChannelId, {
			text: 'Project files',
			attachments: Array.from({ length: 40 }, (_, index) => ({
				name: `Notes${index + 1}.md`,
				kind: 'other' as const,
				url: `${location.origin}/notes-${index + 1}.md`,
			})),
		});
	});
	await page.getByRole('tab', { name: 'Shared', exact: true }).click();
	const panel = page.locator('teams-files-panel');
	const list = panel.locator('.file-list');
	const heading = page.getByRole('columnheader', { name: 'Name', exact: true });
	for (const width of [1280, 390]) {
		await page.setViewportSize({ width, height: 720 });
		await list.evaluate((element) => {
			element.scrollTop = element.scrollHeight;
		});
		expect(await list.evaluate((element) => element.scrollTop)).toBeGreaterThan(0);
		await expect(heading.getByRole('button')).toBeVisible();
		const header = (await heading.boundingBox())!;
		const bounds = (await list.boundingBox())!;
		const padding = await list.evaluate((element) =>
			parseFloat(getComputedStyle(element).paddingTop),
		);
		expect(header.y).toBeGreaterThanOrEqual(bounds.y);
		expect(header.y - bounds.y).toBeLessThanOrEqual(padding + 2);
		await expect(page.getByRole('button', { name: 'Upload', exact: true })).toBeVisible();
		expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
			width,
		);
	}
	await heading.getByRole('button').press('Enter');
	await expect(heading).toHaveAttribute('aria-sort', 'ascending');
	await page.screenshot({ path: test.info().outputPath('files-scrolled-mobile.png') });
});

test('announces only the current Shared file sort and keeps keyboard focus on its control', async ({
	page,
}) => {
	await page.goto('/?local=1&name=Ada&room=files-accessible-sort');
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.getByRole('tab', { name: 'Shared', exact: true }).click();

	const table = page.getByRole('table', { name: 'Shared files', exact: true });
	const sharedOn = table.getByRole('columnheader', { name: 'Shared on', exact: true });
	const name = table.getByRole('columnheader', { name: 'Name', exact: true });
	const sharedBy = table.getByRole('columnheader', { name: 'Shared by', exact: true });
	const sorted = table.locator('th[aria-sort]');

	await expect(sorted).toHaveCount(1);
	await expect(sharedOn).toHaveAttribute('aria-sort', 'descending');

	const nameButton = name.getByRole('button');
	await nameButton.press('Enter');
	await expect(name).toHaveAttribute('aria-sort', 'ascending');
	await expect(nameButton).toBeFocused();
	await expect(sorted).toHaveCount(1);

	await nameButton.press('Space');
	await expect(name).toHaveAttribute('aria-sort', 'descending');
	await expect(nameButton).toBeFocused();

	const authorButton = sharedBy.getByRole('button');
	await authorButton.press('Enter');
	await expect(sharedBy).toHaveAttribute('aria-sort', 'ascending');
	await expect(authorButton).toBeFocused();
	await expect(sorted).toHaveCount(1);
});

test('announces no Shared file results without leaving the search box', async ({ page }) => {
	await page.goto(`/?local=1&name=Ada&room=shared-search-status-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		client.workspace.chat.post(client.getState().selectedChannelId, {
			text: 'Project files',
			attachments: [
				{ name: 'Project notes.md', kind: 'other', url: `${location.origin}/notes.md` },
			],
		});
	});
	await page.getByRole('tab', { name: 'Shared', exact: true }).click();

	const files = page.locator('teams-files-panel');
	const search = files.getByRole('searchbox', { name: 'Search files', exact: true });
	const table = files.getByRole('table', { name: 'Shared files', exact: true });
	const announcement = files.locator('[aria-live="polite"][aria-atomic="true"]');
	await expect(table.getByText('Project notes.md', { exact: true })).toBeVisible();
	await expect(announcement).toBeEmpty();

	await search.fill('no such file');
	await expect(table.getByText('No matching files.', { exact: true })).toBeVisible();
	await expect(announcement).toHaveText('No matching files.');
	await expect(search).toBeFocused();

	await search.fill('notes');
	await expect(table.getByText('Project notes.md', { exact: true })).toBeVisible();
	await expect(announcement).toBeEmpty();
	await expect(search).toBeFocused();
});
