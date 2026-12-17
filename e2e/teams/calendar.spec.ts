import { expect, test, type BrowserContext, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

// Set TEAMS_SHOTS_DIR to keep screenshots of the Calendar app (1366x768 and 375x812).
const shotsDir = process.env.TEAMS_SHOTS_DIR;
const shot = async (page: Page, name: string): Promise<void> => {
	if (shotsDir) await page.screenshot({ path: join(shotsDir, `${name}.png`) });
};

async function open(
	context: BrowserContext,
	name: string,
	room: string,
	clock = false,
): Promise<Page> {
	const page = await context.newPage();
	if (clock) await page.clock.install();
	await page.goto(`/?local=1&name=${name}&room=${room}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	return page;
}
const rail = (page: Page) => page.getByRole('navigation', { name: 'App bar', exact: true });
const calendar = (page: Page) => page.locator('office-ui-calendar-view');
const agenda = (page: Page) => page.locator('office-ui-calendar-agenda');
const count = (page: Page, expr: 'contacts' | 'meetings' | 'chats'): Promise<number> =>
	page.locator('teams-app').evaluate((el, key) => {
		const state = (el as TeamsApp).client!.getState();
		return state[key as 'contacts'].length;
	}, expr);
/** The `datetime-local` value `minutes` from now, rounded down to the minute, in this browser's zone. */
const inMinutes = (minutes: number): string => {
	const d = new Date(Date.now() + minutes * 60_000);
	const p = (n: number): string => String(n).padStart(2, '0');
	return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}`;
};

async function scheduleMeeting(
	page: Page,
	options: {
		title: string;
		startIn: number;
		lengthMinutes?: number;
		attendees?: string[];
		repeat?: string;
		channel?: string;
	},
): Promise<void> {
	await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
	await page.getByRole('button', { name: 'New meeting', exact: true }).first().click();
	const dialog = page.getByRole('dialog', { name: 'New meeting', exact: true });
	await expect(dialog).toBeVisible();
	await dialog.getByRole('textbox', { name: 'Title', exact: true }).fill(options.title);
	await dialog.getByLabel('Start', { exact: true }).fill(inMinutes(options.startIn));
	await dialog
		.getByLabel('End', { exact: true })
		.fill(inMinutes(options.startIn + (options.lengthMinutes ?? 30)));
	if (options.repeat)
		await dialog.getByRole('combobox', { name: /^Repeat/u }).selectOption(options.repeat);
	if (options.channel)
		await dialog
			.getByRole('combobox', { name: /^Channel/u })
			.selectOption({ label: options.channel });
	for (const person of options.attendees ?? [])
		await dialog.getByRole('checkbox', { name: new RegExp(person, 'u') }).check();
	await dialog.getByRole('button', { name: 'Send', exact: true }).click();
	await expect(dialog).toBeHidden();
}

test.use({ viewport: { width: 1366, height: 768 } });

test('calendar exposes only the current local date as today', async ({ browser }) => {
	const context = await browser.newContext({ timezoneId: 'America/New_York' });
	const page = await open(context, 'Ada', `cal-current-date-${Date.now()}`, true);
	await page.clock.setFixedTime(new Date('2026-10-16T01:00:00Z'));
	await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
	const grid = calendar(page);
	const current = grid.locator('button[aria-current="date"]');
	await expect(current).toHaveCount(1);
	await expect(current).toHaveAccessibleName(/October 15, 2026/u);
	await grid.getByRole('button', { name: 'Day', exact: true }).press('Enter');
	await grid.getByRole('button', { name: 'Next day', exact: true }).press('Enter');
	await expect(current).toHaveCount(0);
	await grid.getByRole('button', { name: 'Today', exact: true }).press('Enter');
	await expect(current).toHaveAccessibleName(/October 15, 2026/u);
	await page.emulateMedia({ forcedColors: 'active' });
	await expect(current.locator('.dom')).toHaveCSS('forced-color-adjust', 'none');
	await context.close();
});

test('calendar: toolbar schedules on the date being viewed', async ({ browser }) => {
	const context = await browser.newContext({ timezoneId: 'America/New_York' });
	const page = await open(context, 'Ada', 'cal-new-on-viewed-date', true);
	await page.clock.setFixedTime(new Date('2026-10-15T15:00:00Z'));
	await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
	const grid = calendar(page);
	await grid.getByRole('button', { name: 'Day', exact: true }).click();
	await grid.getByRole('button', { name: 'Next day', exact: true }).click();
	await grid.getByRole('button', { name: 'New meeting', exact: true }).click();
	const dialog = page.getByRole('dialog', { name: 'New meeting', exact: true });
	await expect(dialog.getByLabel('Start', { exact: true })).toHaveValue('2026-10-16T08:00');
	await expect(dialog.getByLabel('End', { exact: true })).toHaveValue('2026-10-16T08:30');
	await dialog.getByRole('textbox', { name: 'Title', exact: true }).fill('Next-day planning');
	await dialog.getByRole('button', { name: 'Send', exact: true }).click();
	await expect(grid.getByRole('button', { name: /^Next-day planning,/u })).toBeVisible();
	await context.close();
});

for (const { season, now, start, end, included } of [
	{
		season: 'spring forward',
		now: '2026-03-01T17:00:00Z',
		start: '2026-03-15T00:30',
		end: '2026-03-15T00:50',
		included: false,
	},
	{
		season: 'fall back',
		now: '2026-10-25T16:00:00Z',
		start: '2026-11-07T23:15',
		end: '2026-11-07T23:45',
		included: true,
	},
]) {
	test(`calendar: agenda uses local dates across ${season}`, async ({ browser }) => {
		const context = await browser.newContext({ timezoneId: 'America/New_York' });
		const page = await open(context, 'Ada', 'cal-agenda-dst', true);
		await page.clock.setFixedTime(new Date(now));
		await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
		await calendar(page).getByRole('button', { name: 'New meeting', exact: true }).click();
		const dialog = page.getByRole('dialog', { name: 'New meeting', exact: true });
		await dialog.getByRole('textbox', { name: 'Title', exact: true }).fill('Agenda boundary');
		await dialog.getByLabel('Start', { exact: true }).fill(start);
		await dialog.getByLabel('End', { exact: true }).fill(end);
		await dialog.getByRole('button', { name: 'Send', exact: true }).click();
		await expect(dialog).toBeHidden();
		await expect.poll(() => count(page, 'meetings')).toBe(1);
		await expect(agenda(page).getByRole('button', { name: /^Agenda boundary,/u })).toHaveCount(
			included ? 1 : 0,
		);
		await context.close();
	});
}

test('calendar: an open agenda refreshes its Join button and expires a finished meeting', async ({
	browser,
}) => {
	const context = await browser.newContext({ timezoneId: 'UTC' });
	try {
		const page = await context.newPage();
		await page.clock.install({ time: new Date('2026-10-15T14:01:00Z') });
		await page.goto('/?local=1&name=Ada&room=cal-agenda-live-clock');
		await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
		await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
		await calendar(page).getByRole('button', { name: 'New meeting', exact: true }).click();
		const dialog = page.getByRole('dialog', { name: 'New meeting', exact: true });
		await dialog.getByRole('textbox', { name: 'Title', exact: true }).fill('Clock refresh');
		await dialog.getByLabel('Start', { exact: true }).fill('2026-10-15T14:17');
		await dialog.getByLabel('End', { exact: true }).fill('2026-10-15T14:47');
		await dialog.getByRole('button', { name: 'Send', exact: true }).click();

		const row = agenda(page).getByRole('button', { name: /^Clock refresh,/u });
		const join = agenda(page).getByRole('button', { name: /join.*clock refresh/iu });
		await expect(row).toBeVisible();
		await expect(join).toHaveCount(0);

		await page.clock.fastForward('02:00');
		await expect(join).toBeVisible();
		await page.clock.fastForward('45:00');
		await expect(row).toHaveCount(0);
	} finally {
		await context.close();
	}
});

test('calendar distinguishes same-title Join buttons by their meeting times', async ({
	browser,
}) => {
	const context = await browser.newContext({ timezoneId: 'UTC', locale: 'en-US' });
	try {
		const page = await context.newPage();
		await page.clock.install({ time: new Date('2026-10-15T14:00:00Z') });
		await page.goto('/?local=1&name=Ada&room=agenda-join-same-title');
		await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
		await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
		for (const [start, end] of [
			['14:05', '14:35'],
			['14:10', '14:40'],
		] as const) {
			await calendar(page).getByRole('button', { name: 'New meeting', exact: true }).click();
			const dialog = page.getByRole('dialog', { name: 'New meeting', exact: true });
			await dialog.getByRole('textbox', { name: 'Title', exact: true }).fill('Agenda review');
			await dialog.getByLabel('Start', { exact: true }).fill('2026-10-15T' + start);
			await dialog.getByLabel('End', { exact: true }).fill('2026-10-15T' + end);
			await dialog.getByRole('button', { name: 'Send', exact: true }).click();
			await expect(dialog).toBeHidden();
		}

		const list = agenda(page);
		const earlier = list.getByRole('button', {
			name: 'Join Agenda review, 2:05 PM - 2:35 PM',
			exact: true,
		});
		const later = list.getByRole('button', {
			name: 'Join Agenda review, 2:10 PM - 2:40 PM',
			exact: true,
		});
		await expect(earlier).toBeVisible();
		await expect(later).toBeVisible();
		await later.focus();
		await page.clock.fastForward('36:00');
		await expect(earlier).toHaveCount(0);
		await expect(later).toBeFocused();
		await page.keyboard.press('Enter');
		await expect(page.locator('office-ui-prejoin')).toBeVisible();
		await expect(page.locator('office-ui-prejoin')).toHaveAttribute('heading', 'Agenda review');
	} finally {
		await context.close();
	}
});
test('calendar: week view, scheduling, details, join and .ics', async ({ browser }) => {
	const room = `cal-${Date.now()}`;
	const context = await browser.newContext({ acceptDownloads: true });
	const ada = await open(context, 'Ada', room);
	const bob = await open(context, 'Bob', room);
	const eve = await open(context, 'Eve', room);
	await expect.poll(() => count(ada, 'contacts')).toBe(2);

	// Calendar follows Teams in the rail and opens a work week with Today highlighted.
	expect(
		await rail(ada)
			.getByRole('button')
			.evaluateAll((els) => els.map((e) => e.getAttribute('aria-label')).slice(2, 5)),
	).toEqual(['Teams', 'Calendar', 'Calls']);
	await rail(ada).getByRole('button', { name: 'Calendar', exact: true }).click();
	await expect(calendar(ada)).toBeVisible();
	await expect(calendar(ada).locator('.column')).toHaveCount(5);
	await expect(
		calendar(ada)
			.getByRole('group', { name: 'Calendar view' })
			.getByRole('button', { pressed: true }),
	).toHaveText('Work week');
	await calendar(ada).getByRole('button', { name: 'Week', exact: true }).click();
	await expect(calendar(ada).locator('.column')).toHaveCount(7);
	await calendar(ada).getByRole('button', { name: 'Day', exact: true }).click();
	await expect(calendar(ada).locator('.column')).toHaveCount(1);
	await calendar(ada).getByRole('button', { name: 'Next day', exact: true }).click();
	await calendar(ada).getByRole('button', { name: 'Today', exact: true }).click();
	await calendar(ada).getByRole('button', { name: 'Work week', exact: true }).click();

	// Schedule a repeating meeting with Bob; Eve is not invited.
	await scheduleMeeting(ada, {
		title: 'Design sync',
		startIn: 3,
		lengthMinutes: 45,
		attendees: ['Bob'],
		repeat: 'daily',
	});
	await expect.poll(() => count(bob, 'meetings')).toBe(1);
	expect(await count(eve, 'meetings')).toBe(0);
	await expect(agenda(ada)).toContainText('Design sync');
	await shot(ada, 'calendar-1366x768-week');

	// Bob sees it in his own calendar, gets the meeting chat with its card and can join from it.
	await rail(bob).getByRole('button', { name: 'Calendar', exact: true }).click();
	await expect(agenda(bob)).toContainText('Design sync');
	await agenda(bob)
		.getByRole('button', { name: /^Design sync/u })
		.first()
		.click();
	const details = bob.getByRole('dialog', { name: 'Design sync', exact: true });
	await expect(details).toBeVisible();
	await expect(details).toContainText('Repeats every day');
	await expect(details).toContainText('Organized by Ada');
	await expect(details.getByRole('button', { name: 'Edit', exact: true })).toHaveCount(0);
	await shot(bob, 'calendar-1366x768-details');
	const [download] = await Promise.all([
		bob.waitForEvent('download'),
		details.getByRole('button', { name: 'Export .ics', exact: true }).click(),
	]);
	expect(download.suggestedFilename()).toBe('Design-sync.ics');
	const ics = await readFile((await download.path())!, 'utf8');
	expect(ics).toContain('BEGIN:VEVENT');
	expect(ics).toContain('SUMMARY:Design sync');
	expect(ics).toContain('RRULE:FREQ=DAILY');
	await details.getByRole('button', { name: 'Meeting chat', exact: true }).click();
	const card = bob.locator('office-ui-chat-list .meeting-card');
	await expect(card).toContainText('Design sync');
	await card.getByRole('button', { name: /^Join/u }).click();
	await expect(bob.locator('office-ui-prejoin')).toBeVisible();
	await expect(bob.locator('office-ui-prejoin')).toHaveAttribute('heading', 'Design sync');
	await bob.getByRole('button', { name: 'Cancel', exact: true }).click();

	// The organizer edits and then cancels; the meeting leaves everyone's calendar.
	// The agenda includes today's meetings on weekends too, when Work week hides them.
	await agenda(ada)
		.getByRole('button', { name: /^Design sync/u })
		.first()
		.click();
	const own = ada.getByRole('dialog', { name: 'Design sync', exact: true });
	await own.getByRole('button', { name: 'Edit', exact: true }).click();
	// A repeating meeting asks whether the change is for this event or the whole series.
	await own.getByRole('radio', { name: 'All events in the series', exact: true }).check();
	await own.getByRole('button', { name: 'Continue', exact: true }).click();
	const form = ada.getByRole('dialog', { name: 'Edit meeting', exact: true });
	await form.getByRole('textbox', { name: 'Title', exact: true }).fill('Design sync v2');
	await form.getByRole('button', { name: 'Save', exact: true }).click();
	await expect(agenda(bob)).toContainText('Design sync v2');
	await agenda(ada)
		.getByRole('button', { name: /^Design sync v2/u })
		.first()
		.click();
	const cancelling = ada.getByRole('dialog', { name: 'Design sync v2', exact: true });
	await cancelling.getByRole('button', { name: 'Cancel meeting' }).click();
	await cancelling.getByRole('radio', { name: 'All events in the series', exact: true }).check();
	await cancelling.getByRole('button', { name: 'Cancel meeting' }).click();
	await ada.getByRole('alertdialog').getByRole('button', { name: 'OK', exact: true }).click();
	await expect.poll(() => count(bob, 'meetings')).toBe(0);
	await context.close();
});

test('calendar: a channel meeting posts a card in the channel and a call can start from it', async ({
	browser,
}) => {
	const room = `calch-${Date.now()}`;
	const context = await browser.newContext();
	const ada = await open(context, 'Ada', room);
	const bob = await open(context, 'Bob', room);
	await scheduleMeeting(ada, { title: 'All hands', startIn: 60, channel: '# General' });
	const card = bob.locator('office-ui-chat-list .meeting-card');
	await expect(card).toContainText('All hands');
	await expect.poll(() => count(bob, 'meetings')).toBe(1);
	await card.getByRole('button', { name: 'Details', exact: true }).click();
	await expect(bob.getByRole('dialog', { name: 'All hands', exact: true })).toContainText(
		'Channel meeting',
	);
	await context.close();
});

test('calendar: a reminder shows five minutes ahead, but not in Do not disturb', async ({
	browser,
}) => {
	test.setTimeout(90_000);
	const room = `calrem-${Date.now()}`;
	const context = await browser.newContext();
	const ada = await open(context, 'Ada', room, true);
	await scheduleMeeting(ada, { title: 'Standup', startIn: 40 });
	await expect(ada.locator('.activity-toast')).toHaveCount(0);
	// A second meeting inside the window: the 15 second check announces it with a toast.
	await scheduleMeeting(ada, { title: 'Starting soon', startIn: 4 });
	await ada.clock.runFor(15_000);
	const toast = ada.locator('.activity-toast', { hasText: 'Starting soon' });
	await expect(toast).toBeVisible({ timeout: 25_000 });
	await expect(toast).toContainText('Starts in');
	await shot(ada, 'calendar-1366x768-reminder');
	await toast.getByRole('button', { name: 'View', exact: true }).click();
	await expect(ada.getByRole('dialog', { name: 'Starting soon', exact: true })).toBeVisible();

	// Do not disturb holds the next reminder back.
	await ada.getByRole('button', { name: 'Close meeting details', exact: true }).click();
	await ada.evaluate(() =>
		(document.querySelector('teams-app') as unknown as TeamsApp).client!.setAvailability('dnd'),
	);
	await scheduleMeeting(ada, { title: 'Quiet one', startIn: 3 });
	await ada.clock.runFor(18_000);
	await expect(ada.locator('.activity-toast', { hasText: 'Quiet one' })).toHaveCount(0);
	await context.close();
});

test('phone: calendar list, details and week view are full screen views', async ({ browser }) => {
	const room = `calphone-${Date.now()}`;
	const context = await browser.newContext({ viewport: { width: 375, height: 812 } });
	const ada = await open(context, 'Ada', room);
	await rail(ada).getByRole('button', { name: 'Calendar', exact: true }).click();
	await expect(agenda(ada)).toBeVisible();
	await expect(calendar(ada)).toBeHidden();
	await agenda(ada).getByRole('button', { name: 'New meeting', exact: true }).click();
	const form = ada.getByRole('dialog', { name: 'New meeting', exact: true });
	const box = (await form.boundingBox())!;
	expect(box.width).toBeGreaterThanOrEqual(370);
	expect(box.height).toBeGreaterThanOrEqual(800);
	await form.getByRole('textbox', { name: 'Title', exact: true }).fill('Phone meeting');
	await form.getByLabel('Start', { exact: true }).fill(inMinutes(90));
	await form.getByLabel('End', { exact: true }).fill(inMinutes(120));
	await shot(ada, 'calendar-375x812-new-meeting');
	await form.getByRole('button', { name: 'Send', exact: true }).click();
	await expect(agenda(ada)).toContainText('Phone meeting');
	await shot(ada, 'calendar-375x812-agenda');
	await agenda(ada)
		.getByRole('button', { name: /^Phone meeting/u })
		.click();
	const details = ada.getByRole('dialog', { name: 'Phone meeting', exact: true });
	await expect(details).toBeVisible();
	await shot(ada, 'calendar-375x812-details');
	await details.getByRole('button', { name: 'Close meeting details', exact: true }).click();
	await ada.getByRole('button', { name: 'Open calendar', exact: true }).click();
	await expect(calendar(ada)).toBeVisible();
	await expect(agenda(ada)).toBeHidden();
	await expect(calendar(ada).locator('.column')).toHaveCount(1);
	await shot(ada, 'calendar-375x812-day');
	expect(await ada.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(375);
	await ada.getByRole('button', { name: 'Upcoming meetings', exact: true }).click();
	await expect(agenda(ada)).toBeVisible();
	await context.close();
});

test('calendar: keyboard schedules a meeting on a chosen work-week day', async ({ browser }) => {
	const context = await browser.newContext({ timezoneId: 'UTC' });
	try {
		const page = await context.newPage();
		await page.clock.setFixedTime(new Date('2026-10-15T11:00:00Z'));
		await page.goto('/?local=1&name=Ada&room=keyboard-calendar');
		await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
		await calendar(page).getByRole('button', { name: 'Next week', exact: true }).click();
		await calendar(page).getByRole('button', { name: 'New meeting', exact: true }).focus();
		await page.keyboard.press('Tab');
		await expect(
			calendar(page).getByRole('button', {
				name: 'New meeting: Monday, October 19, 2026',
			}),
		).toBeFocused();
		await page.keyboard.press('Tab');
		await expect(
			calendar(page).getByRole('button', {
				name: 'New meeting: Tuesday, October 20, 2026',
			}),
		).toBeFocused();
		await page.keyboard.press('Space');
		const dialog = page.getByRole('dialog', { name: 'New meeting', exact: true });
		await expect(dialog.getByLabel('Start', { exact: true })).toHaveValue('2026-10-20T08:00');
		await expect(dialog.getByLabel('End', { exact: true })).toHaveValue('2026-10-20T08:30');
		await dialog.getByRole('textbox', { name: 'Title', exact: true }).fill('Planning review');
		await dialog.getByRole('button', { name: 'Send', exact: true }).click();
		await expect(
			calendar(page)
				.getByRole('group', { name: 'Tuesday, October 20' })
				.getByRole('button', { name: /^Planning review/u }),
		).toHaveCount(1);
	} finally {
		await context.close();
	}
});

test('calendar: editing across the repeated hour preserves the original instants and duration', async ({
	browser,
}) => {
	const context = await browser.newContext({ timezoneId: 'America/New_York' });
	try {
		const page = await open(context, 'Ada', 'cal-edit-repeated-hour', true);
		await page.clock.setFixedTime(new Date('2026-11-01T04:00:00Z'));
		await page.locator('teams-app').evaluate((element) => {
			const client = (element as TeamsApp).client!;
			client.createMeeting({
				title: 'Overnight handover',
				start: Date.parse('2026-11-01T05:50:00Z'),
				end: Date.parse('2026-11-01T06:20:00Z'),
			});
		});
		await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
		const edit = async (title: string, rowName: RegExp): Promise<void> => {
			await agenda(page).getByRole('button', { name: rowName }).click();
			await page
				.getByRole('dialog', { name: title, exact: true })
				.getByRole('button', { name: 'Edit', exact: true })
				.click();
		};
		const form = page.getByRole('dialog', { name: 'Edit meeting', exact: true });
		const start = form.getByLabel('Start', { exact: true });
		const end = form.getByLabel('End', { exact: true });
		await edit('Overnight handover', /^Overnight handover,/u);
		await expect(start).toHaveValue('2026-11-01T01:50');
		await expect(end).toHaveValue('2026-11-01T01:20');
		await form.getByRole('textbox', { name: 'Title', exact: true }).fill('Renamed handover');
		await form.getByRole('button', { name: 'Save', exact: true }).click();
		await expect(form).toBeHidden();
		const storedTimes = () =>
			page.locator('teams-app').evaluate((element) => {
				const meeting = (element as TeamsApp).client!.getState().meetings[0]!;
				return [new Date(meeting.start).toISOString(), new Date(meeting.end).toISOString()];
			});
		await expect
			.poll(storedTimes)
			.toEqual(['2026-11-01T05:50:00.000Z', '2026-11-01T06:20:00.000Z']);

		await edit('Renamed handover', /^Renamed handover,/u);
		await start.fill('2026-11-01T03:00');
		await expect(end).toHaveValue('2026-11-01T03:30');
		await form.getByRole('button', { name: 'Save', exact: true }).click();
		await expect(form).toBeHidden();
		await expect
			.poll(storedTimes)
			.toEqual(['2026-11-01T08:00:00.000Z', '2026-11-01T08:30:00.000Z']);
	} finally {
		await context.close();
	}
});

test('calendar: labels both offsets when a meeting spans the repeated hour', async ({
	browser,
}) => {
	const context = await browser.newContext({ timezoneId: 'America/New_York' });
	try {
		const page = await open(context, 'Ada', 'cal-label-repeated-hour', true);
		await page.clock.setFixedTime(new Date('2026-11-01T04:00:00Z'));
		await page.locator('teams-app').evaluate((element) => {
			const client = (element as TeamsApp).client!;
			client.createMeeting({
				title: 'Repeated-hour handover',
				start: Date.parse('2026-11-01T05:30:00Z'),
				end: Date.parse('2026-11-01T06:30:00Z'),
			});
			client.createMeeting({
				title: 'Morning briefing',
				start: Date.parse('2026-11-01T08:30:00Z'),
				end: Date.parse('2026-11-01T09:00:00Z'),
			});
		});
		await rail(page).getByRole('button', { name: 'Calendar', exact: true }).click();
		const shifted = /1:30\s+AM GMT-4 - 1:30\s+AM GMT-5/u;
		const row = agenda(page).getByRole('button', { name: /^Repeated-hour handover,/u });
		await expect(row).toHaveAccessibleName(shifted);
		await expect(row).toContainText(shifted);
		await expect(
			agenda(page).getByRole('button', { name: /^Morning briefing,/u }),
		).toHaveAccessibleName(/3:30\s+AM - 4:00\s+AM$/u);
		await calendar(page).getByRole('button', { name: 'Day', exact: true }).click();
		await expect(
			calendar(page).getByRole('button', { name: /^Repeated-hour handover,/u }),
		).toHaveAccessibleName(shifted);
		await row.click();
		const details = page.getByRole('dialog', { name: 'Repeated-hour handover', exact: true });
		await expect(details).toContainText(shifted);
	} finally {
		await context.close();
	}
});

test('recurring meeting scope takes keyboard focus and Back restores its action', async ({
	page,
}) => {
	await page.goto(`/?local=1&name=Ada&room=recurring-scope-focus-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible();
	const title = 'Weekly design review';
	await scheduleMeeting(page, { title, startIn: 10, repeat: 'weekly' });
	const entry = agenda(page)
		.getByRole('button', { name: /^Weekly design review/u })
		.first();
	await entry.press('Enter');
	const details = page.getByRole('dialog', { name: title, exact: true });
	await expect(details).toBeVisible();

	for (const [action, defaultScope] of [
		['Edit', 'This event'],
		['Cancel meeting', 'This event only'],
	] as const) {
		const actionButton = details.getByRole('button', { name: action, exact: true }).first();
		await actionButton.press('Enter');
		const current = details.getByRole('radio', { name: defaultScope, exact: true });
		const series = details.getByRole('radio', { name: 'All events in the series', exact: true });
		await expect(current).toBeFocused();
		await expect(current).toBeChecked();
		await page.keyboard.press('ArrowDown');
		await expect(series).toBeFocused();
		await expect(series).toBeChecked();
		await details.getByRole('button', { name: 'Back', exact: true }).press('Enter');
		await expect(current).toHaveCount(0);
		await expect(actionButton).toBeFocused();
	}
	await expect(page.getByRole('alertdialog')).toHaveCount(0);
});
