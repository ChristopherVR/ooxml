import { expect, openSurface, test } from './support/suite';

test.use({ timezoneId: 'UTC' });

test('Teams Calendar returns focus to the agenda meeting after either keyboard close action', async ({
	page,
}) => {
	await page.clock.setFixedTime(new Date('2026-10-15T10:00:00Z'));
	await openSurface(page, 'teams');
	const teams = page.locator('teams-app');
	await teams
		.getByRole('navigation', { name: 'App bar', exact: true })
		.getByRole('button', { name: 'Calendar', exact: true })
		.click();
	await teams.getByRole('button', { name: 'New meeting', exact: true }).first().click();
	const create = teams.getByRole('dialog', { name: 'New meeting', exact: true });
	await create.getByRole('textbox', { name: 'Title', exact: true }).fill('Keyboard calendar check');
	await create.getByLabel('Start', { exact: true }).fill('2026-10-15T10:30');
	await create.getByLabel('End', { exact: true }).fill('2026-10-15T11:00');
	await create.getByRole('button', { name: 'Send', exact: true }).click();
	await expect(create).toBeHidden();
	const meeting = teams
		.locator('office-ui-calendar-agenda')
		.getByRole('button', { name: /^Keyboard calendar check/u })
		.first();
	await meeting.focus();
	await expect(meeting).toBeFocused();
	await page.keyboard.press('Enter');
	const details = teams.getByRole('dialog', { name: 'Keyboard calendar check', exact: true });
	await expect(details).toBeVisible();
	const close = details.getByRole('button', { name: 'Close meeting details', exact: true });
	await expect(close).toBeFocused();
	await page.keyboard.press('Tab');
	await expect(details.getByRole('button', { name: 'Join', exact: true })).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(details).toBeHidden();
	await expect(meeting).toBeFocused();

	await page.keyboard.press('Enter');
	await expect(close).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(details).toBeHidden();
	await expect(meeting).toBeFocused();
});
