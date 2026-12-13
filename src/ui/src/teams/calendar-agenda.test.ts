import type { MeetingView } from 'ooxml-core/teams';
import { registerOfficeUi } from '../index';
import type { OfficeUiCalendarAgenda } from './calendar-agenda';

beforeAll(() => registerOfficeUi());
afterEach(() => {
	document.body.replaceChildren();
	vi.useRealTimers();
});

it('updates an open agenda without any changes to the meetings property', async () => {
	vi.useFakeTimers();
	const now = Date.UTC(2026, 9, 15, 14, 1);
	vi.setSystemTime(now);
	const meeting: MeetingView = {
		id: 'review',
		title: 'Review',
		description: '',
		organizerId: 'ada',
		organizerName: 'Ada',
		zone: 'UTC',
		start: now + 16 * 60_000,
		end: now + 46 * 60_000,
		repeat: 'none',
		attendees: [],
		createdAt: now,
		cancelled: false,
		live: false,
		mine: true,
	};
	const agenda = document.createElement('office-ui-calendar-agenda') as OfficeUiCalendarAgenda;
	agenda.zone = 'UTC';
	agenda.meetings = [meeting];
	document.body.append(agenda);
	await agenda.updateComplete;

	expect(agenda.shadowRoot?.querySelector('button.row')).not.toBeNull();
	expect(agenda.shadowRoot?.querySelector('button.join')).toBeNull();

	await vi.advanceTimersByTimeAsync(60_000);
	await agenda.updateComplete;
	expect(agenda.shadowRoot?.querySelector('button.join')?.getAttribute('aria-label')).toBe(
		'Join Review, 2:17 PM - 2:47 PM',
	);

	await vi.advanceTimersByTimeAsync(45 * 60_000);
	await agenda.updateComplete;
	expect(agenda.shadowRoot?.querySelector('button.row')).toBeNull();
});

it('distinguishes Join buttons for same-title meetings at different times', async () => {
	const now = Date.UTC(2026, 9, 15, 14, 0);
	const meeting = (id: string, minutes: number): MeetingView => ({
		id,
		title: 'Review',
		description: '',
		organizerId: 'ada',
		organizerName: 'Ada',
		zone: 'UTC',
		start: now + minutes * 60_000,
		end: now + (minutes + 30) * 60_000,
		repeat: 'none',
		attendees: [],
		createdAt: now,
		cancelled: false,
		live: false,
		mine: true,
	});
	const agenda = document.createElement('office-ui-calendar-agenda') as OfficeUiCalendarAgenda;
	agenda.now = now;
	agenda.zone = 'UTC';
	agenda.locale = 'en';
	agenda.meetings = [meeting('later', 10), meeting('earlier', 5)];
	document.body.append(agenda);
	await agenda.updateComplete;

	const buttons = [
		...(agenda.shadowRoot?.querySelectorAll<HTMLButtonElement>('button.join') ?? []),
	];
	expect(buttons.map((button) => button.getAttribute('aria-label'))).toEqual([
		'Join Review, 2:05 PM - 2:35 PM',
		'Join Review, 2:10 PM - 2:40 PM',
	]);
	const onJoin = vi.fn();
	agenda.addEventListener('office-agenda-join', onJoin);
	buttons[1]?.click();
	expect(onJoin).toHaveBeenCalledWith(expect.objectContaining({ detail: { meetingId: 'later' } }));
});
