import { describe, expect, it } from 'vitest';
import { calendarTime, parseCalendar } from './calendar';
import { describeAttendees, describeRecurrence } from './calendar-text';
import { parseEml } from './eml';
import { formatAddress, formatWhen, headerFields } from './header-fields';
import { parseMsg } from './msg';
import { buildMsg } from './test-support/msg-builder';
import { printHtml } from './test-support/pdf-print';

const INVITE = [
	'BEGIN:VCALENDAR',
	'METHOD:REQUEST',
	'BEGIN:VTIMEZONE',
	'TZID:Europe/Berlin',
	'END:VTIMEZONE',
	'BEGIN:VEVENT',
	'SUMMARY:Quarterly review\\, part 2',
	'DTSTART;TZID="Europe/Berlin":20260310T100000',
	'DTEND;TZID="Europe/Berlin":20260310T113000',
	'LOCATION:Room 4\\; second floor',
	'ORGANIZER;CN="Ann Example":mailto:ann@example.test',
	'DESCRIPTION:A long description that is folded over',
	'  two lines',
	'END:VEVENT',
	'BEGIN:VEVENT',
	'SUMMARY:Ignored second event',
	'END:VEVENT',
	'END:VCALENDAR',
].join('\r\n');

describe('parseCalendar', () => {
	it('reads the first event: summary, times in their zone, location and organizer', () => {
		const event = parseCalendar(INVITE)!;
		expect(event.method).toBe('REQUEST');
		expect(event.summary).toBe('Quarterly review, part 2');
		expect(event.location).toBe('Room 4; second floor');
		expect(event.organizer).toEqual({ name: 'Ann Example', address: 'ann@example.test' });
		expect(event.start).toEqual({ date: new Date('2026-03-10T09:00:00Z') });
		expect(event.end).toEqual({ date: new Date('2026-03-10T10:30:00Z') });
	});

	it('keeps UTC, floating, unknown-zone and all-day times', () => {
		expect(calendarTime('20260704T120000Z')).toEqual({ date: new Date('2026-07-04T12:00:00Z') });
		expect(calendarTime('20260704T120000')).toEqual({
			date: new Date('2026-07-04T12:00:00Z'),
			floating: true,
		});
		expect(calendarTime('20260704T120000', 'W. Europe Standard Time')).toEqual({
			date: new Date('2026-07-04T12:00:00Z'),
			floating: true,
			zone: 'W. Europe Standard Time',
		});
		expect(calendarTime('20260704')).toMatchObject({ floating: true, allDay: true });
		expect(calendarTime('2026-07-04')).toBeUndefined();
		expect(parseCalendar('BEGIN:VCALENDAR\r\nEND:VCALENDAR')).toBeUndefined();
	});

	it('formats when a meeting is as one range, all-day ends inclusive', () => {
		const event = parseCalendar(INVITE)!;
		// One date and the two times, joined by the runtime's range dash, in plain spaces.
		expect(formatWhen(event, { timeZone: 'UTC' })).toMatch(
			/^Tuesday, March 10, 2026, 9:00 \S 10:30 AM$/,
		);
		const allDay = parseCalendar(
			'BEGIN:VEVENT\r\nDTSTART;VALUE=DATE:20260704\r\nDTEND;VALUE=DATE:20260705\r\nEND:VEVENT',
		)!;
		expect(formatWhen(allDay, {})).toBe('Saturday, July 4, 2026');
	});
});

const message = (calendar: ReturnType<typeof parseCalendar>) =>
	({ subject: '', to: [], cc: [], bcc: [], attachments: [], calendar }) as never;

const MOVED = new Date('2026-03-11T10:00:00Z');

describe('recurrence and attendees', () => {
	const event = (lines: string[]) =>
		parseCalendar(['BEGIN:VEVENT', ...lines, 'END:VEVENT'].join('\r\n'))!;

	it('reads the first RRULE and every ATTENDEE with its role and answer', () => {
		const parsed = event([
			'RRULE:FREQ=WEEKLY;BYDAY=MO,WE',
			'RRULE:FREQ=DAILY',
			'ORGANIZER;CN=Ann:mailto:ann@example.test',
			'ATTENDEE;CN="Bob, B.";ROLE=req-participant;PARTSTAT=ACCEPTED:mailto:bob@example.test',
			'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:cy@example.test',
			'ATTENDEE:MAILTO:',
		]);
		expect(parsed.recurrence).toBe('FREQ=WEEKLY;BYDAY=MO,WE');
		expect(parsed.attendees).toEqual([
			{ name: 'Bob, B.', address: 'bob@example.test', role: 'req-participant', status: 'ACCEPTED' },
			{ address: 'cy@example.test', status: 'NEEDS-ACTION' },
			{},
		]);
		expect(describeAttendees(parsed.attendees!, formatAddress)).toBe(
			'Bob, B. <bob@example.test> (required, accepted); cy@example.test (no reply)',
		);
	});

	it('leaves out what an alarm inside the event says', () => {
		const parsed = event([
			'SUMMARY:Sync',
			'ATTENDEE:mailto:bob@example.test',
			'BEGIN:VALARM',
			'SUMMARY:Reminder',
			'ATTENDEE:mailto:alarm@example.test',
			'END:VALARM',
			'LOCATION:Room 1',
		]);
		expect(parsed).toMatchObject({ summary: 'Sync', location: 'Room 1' });
		expect(parsed.attendees).toEqual([{ address: 'bob@example.test' }]);
	});

	it('bounds the attendees it keeps', () => {
		const lines = Array.from({ length: 500 }, (_, i) => `ATTENDEE:mailto:a${i}@example.test`);
		const calendar = event(lines);
		expect(calendar.attendees).toHaveLength(200);
		expect(calendar.moreAttendees).toBe(300);
		expect(new Map(headerFields(message(calendar), {})).get('Attendees:')).toMatch(
			/; and 300 more$/,
		);
	});

	it('lists the changed dates of a series and the other events of the part', () => {
		const part = (...events: string[][]) =>
			parseCalendar(
				[
					'BEGIN:VCALENDAR',
					...events.flatMap((lines) => ['BEGIN:VEVENT', ...lines, 'END:VEVENT']),
					'END:VCALENDAR',
				].join('\r\n'),
			)!;
		const series = ['SUMMARY:Series', 'RRULE:FREQ=DAILY'];
		const moved = ['SUMMARY:Moved', 'RECURRENCE-ID:20260311T100000Z'];
		expect(part(moved, series, moved, ['SUMMARY:Other'])).toEqual({
			summary: 'Series',
			recurrence: 'FREQ=DAILY',
			exceptions: 2,
			dates: [
				{ kind: 'changed', date: { date: MOVED }, summary: 'Moved' },
				{ kind: 'changed', date: { date: MOVED }, summary: 'Moved' },
			],
			moreEvents: 1,
			otherEvents: [{ summary: 'Other' }],
		});
		const single = part(moved, moved);
		expect(single).toEqual({
			summary: 'Moved',
			moreEvents: 1,
			otherEvents: [{ summary: 'Moved' }],
		});
		const many = part(
			series,
			['SUMMARY:Lunch', 'LOCATION:Hall', 'DTSTART;VALUE=DATE:20260704', 'STATUS:CANCELLED'],
			...Array.from({ length: 24 }, () => ['SUMMARY:Other']),
		);
		const fields = new Map(headerFields(message(many), {}));
		expect(fields.get('Other events:')).toMatch(
			/^Lunch, Hall: Saturday, July 4, 2026 \(cancelled\); Other; /,
		);
		expect(fields.get('Note:')).toBe('The invitation holds 5 more events, not shown here.');
	});

	it('says what became of each single date', () => {
		const calendar = parseCalendar(
			[
				'BEGIN:VEVENT',
				'SUMMARY:Series',
				'LOCATION:Room 1',
				'RRULE:FREQ=DAILY',
				'EXDATE;TZID=Europe/Berlin:20260310T100000',
				'RDATE;VALUE=PERIOD:20260401T100000Z/PT1H',
				'END:VEVENT',
				'BEGIN:VEVENT',
				'RECURRENCE-ID:20260311T100000Z',
				'SUMMARY:Series',
				'LOCATION:Room 2',
				'DTSTART:20260312T150000Z',
				'DTEND:20260312T160000Z',
				'END:VEVENT',
				'BEGIN:VEVENT',
				'RECURRENCE-ID:20260313T100000Z',
				'STATUS:CANCELLED',
				'END:VEVENT',
			].join('\r\n'),
		)!;
		const fields = new Map(headerFields(message(calendar), { timeZone: 'UTC' }));
		expect(fields.get('Repeats:')).toBe('Every day');
		expect(fields.get('Single dates:')).toMatch(
			/^Cancelled: .*March 10, 2026.* 9:00 AM; .*March 13, 2026.* 10:00 AM\. Added: .*April 1, 2026.*\. Changed: .*March 11, 2026.* 10:00 AM is now .*March 12, 2026, 3:00 \S 4:00 PM, Room 2\.$/,
		);
	});

	it('marks the other events of a cancellation as cancelled', () => {
		const text = ['SUMMARY:One', 'SUMMARY:Two'].map(
			(line) => `BEGIN:VEVENT\r\n${line}\r\nEND:VEVENT`,
		);
		const calendar = parseCalendar(
			['BEGIN:VCALENDAR', 'METHOD:CANCEL', ...text, 'END:VCALENDAR'].join('\r\n'),
		)!;
		expect(calendar.otherEvents).toEqual([{ summary: 'Two', cancelled: true }]);
	});

	it('only counts a change that also holds for all later dates', () => {
		const calendar = parseCalendar(
			'BEGIN:VEVENT\r\nRRULE:FREQ=DAILY\r\nEND:VEVENT\r\nBEGIN:VEVENT\r\nRECURRENCE-ID;RANGE=THISANDFUTURE:20260311T100000Z\r\nEND:VEVENT',
		)!;
		expect(calendar).toEqual({ recurrence: 'FREQ=DAILY', exceptions: 1 });
	});

	it('counts the dates past the first 30, and those it cannot read', () => {
		const dates = Array.from({ length: 28 }, (_, i) => `202604${String(i + 1).padStart(2, '0')}`);
		const calendar = event([
			'RRULE:FREQ=DAILY',
			`EXDATE;VALUE=DATE:${dates.join(',')}`,
			`EXDATE;VALUE=DATE:soon,${dates.join(',')}`,
		]);
		expect(calendar.dates!.length).toBeLessThanOrEqual(30);
		expect(new Map(headerFields(message(calendar), {})).get('Repeats:')).toBe(
			'Every day (28 more dates are added, changed or cancelled, not listed here)',
		);
		expect(event(['RRULE:FREQ=DAILY', 'EXDATE:soon'])).toEqual({
			recurrence: 'FREQ=DAILY',
			exceptions: 1,
		});
	});

	it('lists cancelled and added dates of an event in the order of their kind', () => {
		const calendar = event([
			'RRULE:FREQ=DAILY',
			'EXDATE:20260311T100000Z,20260312T100000Z',
			'RDATE:20260401T100000Z',
		]);
		const fields = new Map(headerFields(message(calendar), {}));
		expect(fields.get('Repeats:')).toBe('Every day');
		expect(fields.get('Single dates:')).toMatch(/^Cancelled: .*; .*\. Added: .*\.$/);
	});

	it('puts the common recurrence rules into words', () => {
		const words = (rule: string) => describeRecurrence(rule, 'en-US');
		expect(words('FREQ=DAILY')).toBe('Every day');
		expect(words('FREQ=DAILY;INTERVAL=3;COUNT=10')).toBe('Every 3 days, 10 times');
		expect(words('FREQ=WEEKLY;BYDAY=MO,WE,FR')).toBe('Every week on Monday, Wednesday and Friday');
		expect(words('FREQ=WEEKLY;INTERVAL=2;UNTIL=20261231T000000Z')).toBe(
			'Every 2 weeks, until 2026-12-31 (UTC)',
		);
		expect(words('FREQ=DAILY;UNTIL=20261231')).toBe('Every day, until 2026-12-31');
		expect(words('FREQ=MONTHLY;BYMONTHDAY=15')).toBe('Every month on day 15');
		expect(words('FREQ=MONTHLY;BYMONTHDAY=1,15')).toBe('Every month on day 1 and 15');
		expect(words('FREQ=MONTHLY;BYDAY=2TU')).toBe('Every month on the second Tuesday');
		expect(words('FREQ=MONTHLY;BYDAY=-1FR;COUNT=1')).toBe('Every month on the last Friday, 1 time');
		expect(words('FREQ=YEARLY;BYMONTH=6;BYMONTHDAY=4')).toBe('Every year on June 4');
		expect(words('freq=yearly')).toBe('Every year');
		expect(words('FREQ=MONTHLY;BYMONTHDAY=-1')).toBe('Every month on the last day');
		expect(words('FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=-1')).toBe(
			'Every year on the last day of February',
		);
		expect(words('FREQ=YEARLY;BYMONTH=3;BYDAY=2TU')).toBe(
			'Every year on the second Tuesday of March',
		);
		expect(words('FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1')).toBe(
			'Every month on the last weekday',
		);
		expect(words('FREQ=MONTHLY;BYDAY=SU,SA;BYSETPOS=1')).toBe(
			'Every month on the first weekend day',
		);
	});

	it('shows a rule it cannot put into words as written, and says so', () => {
		for (const rule of [
			'FREQ=HOURLY',
			'FREQ=MONTHLY;BYDAY=MO',
			'FREQ=WEEKLY;BYSETPOS=1',
			'FREQ=WEEKLY;BYDAY=2MO',
			'FREQ=DAILY;BYDAY=MO',
			'FREQ=DAILY;INTERVAL=0',
			'FREQ=DAILY;INTERVAL=1e2',
			'FREQ=DAILY;COUNT=3;UNTIL=20260101',
			'FREQ=YEARLY;BYMONTH=13;BYMONTHDAY=1',
			'FREQ=MONTHLY;BYMONTHDAY=32',
			'FREQ=MONTHLY;BYMONTHDAY=-2',
			'FREQ=MONTHLY;BYMONTHDAY=-1;BYDAY=MO',
			'FREQ=YEARLY;BYDAY=2MO',
			'FREQ=YEARLY;BYMONTH=1,3;BYMONTHDAY=-1',
			'FREQ=MONTHLY;BYDAY=MO;BYSETPOS=9',
			'FREQ=MONTHLY;BYSETPOS=1',
			'FREQ=MONTHLY;BYDAY=-2MO',
			// Every part counts, however long the list is.
			'FREQ=MONTHLY;BYDAY=1MO,1TU,1WE,1TH,1FR,2MO,2TU,2WE,XX',
			'FREQ=DAILY;FREQ=WEEKLY',
			'nonsense',
		])
			expect(describeRecurrence(rule, 'en-US')).toBe(
				`A repeating rule not described here (${rule})`,
			);
		expect(describeRecurrence('X'.repeat(100_000))).toHaveLength(
			'A repeating rule not described here ()'.length + 120,
		);
	});

	it('prints Repeats, Organizer and Attendees in the header block', async () => {
		const calendar = event([
			'SUMMARY:Sync',
			'DTSTART:20260310T100000Z',
			'RRULE:FREQ=WEEKLY;BYDAY=TU',
			'ORGANIZER;CN=Ann:mailto:ann@example.test',
			'ATTENDEE;CN=Bob;ROLE=OPT-PARTICIPANT;PARTSTAT=TENTATIVE:mailto:bob@example.test',
		]);
		const fields = headerFields(
			{ subject: '', to: [], cc: [], bcc: [], attachments: [], calendar } as never,
			{
				locale: 'en-US',
				timeZone: 'UTC',
			},
		);
		expect(Object.fromEntries(fields)).toMatchObject({
			'Repeats:': 'Every week on Tuesday',
			'Organizer:': 'Ann <ann@example.test>',
			'Attendees:': 'Bob <bob@example.test> (optional, tentative)',
		});
		const { page } = await printHtml('<p>Body</p>', { timeZone: 'UTC' }, { calendar });
		const text = page.spans.map((span) => span.text).join('|');
		expect(text).toContain('Repeats:');
		expect(text).toContain('Every week on Tuesday');
		expect(text).toContain('Attendees:');
	});
});

describe('calendar items in messages', () => {
	it('reads the invitation of an .eml and prints When and Where in the header', async () => {
		const eml = [
			'From: ann@example.test',
			'To: bob@example.test',
			'Subject: Quarterly review',
			'MIME-Version: 1.0',
			'Content-Type: multipart/alternative; boundary="b"',
			'',
			'--b',
			'Content-Type: text/plain',
			'',
			'You are invited.',
			'--b',
			'Content-Type: text/calendar; method=REQUEST; charset=UTF-8',
			'',
			INVITE,
			'--b--',
		].join('\r\n');
		const message = parseEml(new TextEncoder().encode(eml));
		expect(message.calendar?.location).toBe('Room 4; second floor');
		const { page } = await printHtml(
			'<p>Body</p>',
			{ timeZone: 'UTC' },
			{
				calendar: message.calendar!,
			},
		);
		const text = page.spans.map((span) => span.text).join('|');
		expect(text).toContain('When:');
		expect(text).toContain('Tuesday, March 10, 2026');
		expect(text).toContain('Where:');
		expect(text).toContain('Room 4; second floor');
	});

	it('reads the start and end of an Outlook meeting request', () => {
		const start = new Date('2026-05-01T13:00:00Z');
		const end = new Date('2026-05-01T14:00:00Z');
		const message = parseMsg(
			buildMsg({
				props: [
					{ id: 0x0037, unicode: 'Planning' },
					{ id: 0x001a, unicode: 'IPM.Schedule.Meeting.Request' },
					{ id: 0x0060, time: start },
					{ id: 0x0061, time: end },
				],
			}),
		);
		expect(message.calendar).toEqual({
			method: 'REQUEST',
			summary: 'Planning',
			start: { date: start },
			end: { date: end },
		});
		const note = parseMsg(
			buildMsg({
				props: [
					{ id: 0x001a, unicode: 'IPM.Note' },
					{ id: 0x0060, time: start },
				],
			}),
		);
		expect(note.calendar).toBeUndefined();
	});
});
