import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';

test.use({ timezoneId: 'America/New_York' });

test('calendar refuses a skipped local time instead of silently moving the meeting', async ({
	page,
}) => {
	await page.clock.setFixedTime(new Date('2026-03-08T05:31:00Z'));
	await page.goto(`/?local=1&name=Ada&room=calendar-skipped-time-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	await page
		.getByRole('navigation', { name: 'App bar', exact: true })
		.getByRole('button', { name: 'Calendar', exact: true })
		.click();
	const calendar = page.locator('office-ui-calendar-view');
	await calendar.getByRole('button', { name: 'New meeting', exact: true }).click();
	const dialog = page.getByRole('dialog', { name: 'New meeting', exact: true });
	await dialog.getByRole('textbox', { name: 'Title', exact: true }).fill('Clock change review');
	const start = dialog.getByLabel('Start', { exact: true });
	const end = dialog.getByLabel('End', { exact: true });
	const send = dialog.getByRole('button', { name: 'Send', exact: true });
	const event = page
		.locator('office-ui-calendar-agenda')
		.getByRole('button', { name: /^Clock change review,/u });

	await start.fill('2026-03-08T02:15');
	await end.fill('2026-03-08T04:00');
	await send.click();
	await expect(dialog).toBeVisible();
	await expect(dialog.getByRole('alert')).toHaveText(/does not occur in your time zone/u);
	await expect(start).toHaveValue('2026-03-08T02:15');
	await expect(event).toHaveCount(0);

	await start.fill('2026-03-08T01:45');
	await end.fill('2026-03-08T02:30');
	await send.click();
	await expect(dialog.getByRole('alert')).toHaveText(/does not occur in your time zone/u);
	await expect(end).toHaveValue('2026-03-08T02:30');
	await expect(event).toHaveCount(0);

	await end.fill('2026-03-08T03:15');
	await send.click();
	await expect(dialog).toBeHidden();
	await event.click();
	const details = page.getByRole('dialog', { name: 'Clock change review', exact: true });
	const pending = page.waitForEvent('download');
	await details.getByRole('button', { name: 'Export .ics', exact: true }).click();
	const path = await (await pending).path();
	if (!path) throw new Error('Calendar export was not downloaded');
	const calendarFile = await readFile(path, 'utf8');
	expect(calendarFile).toContain('DTSTART;TZID=America/New_York:20260308T014500');
	expect(calendarFile).toContain('DTEND;TZID=America/New_York:20260308T031500');
});
