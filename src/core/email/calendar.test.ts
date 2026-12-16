import { describe, expect, it } from 'vitest';
import { calendarTime, parseCalendar } from './calendar';
import { parseEml } from './eml';
import { formatWhen } from './header-fields';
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
