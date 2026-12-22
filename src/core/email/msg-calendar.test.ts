import { describe, expect, it } from 'vitest';
import { describeDates } from './calendar-dates';
import { formatWhen, headerFields } from './header-fields';
import { msgRecurrence } from './msg-recurrence';
import { msgAllDay } from './msg-time-zone';
import { parseMsg } from './msg';
import {
	APPOINTMENT_SET,
	buildMsg,
	fromHex,
	MEETING_SET,
	type MsgProp,
	type MsgSpec,
} from './test-support/msg-builder';

/** The yearly series with one exception of [MS-OXOCAL] 4.1.1.2. */
const YEARLY =
	'043004300D200200000040FA01000C0000000000000013000000232000000A000000000000000100000060CCE40C01000000A0D7E40CA0C1DC0CDF80E95A0630000009300000E0010000FE010000010080D9E40C9ED9E40C40CEE40C00000000000004000000000000000000000000000000';

interface Pattern {
	frequency: number;
	type: number;
	period: number;
	detail?: number[];
	end?: number;
	count?: number;
	deleted?: number;
	calendar?: number;
	from?: Date;
	until?: Date;
}
const minutes = (date: Date) => (date.getTime() - Date.UTC(1601, 0, 1)) / 60_000;
function pattern(spec: Pattern): Uint8Array {
	const words = [0x3004, 0x3004, spec.frequency, spec.type, spec.calendar ?? 0];
	const longs = [
		0,
		spec.period,
		0,
		...(spec.detail ?? []),
		spec.end ?? 0x2023,
		spec.count ?? 0,
		1,
		spec.deleted ?? 0,
		...Array.from({ length: spec.deleted ?? 0 }, () => 1),
		0,
		minutes(spec.from ?? new Date('2026-03-02T00:00:00Z')),
		minutes(spec.until ?? new Date('4500-08-31T00:00:00Z')),
	];
	const bytes = new Uint8Array(10 + longs.length * 4);
	const view = new DataView(bytes.buffer);
	words.forEach((word, at) => view.setUint16(at * 2, word, true));
	longs.forEach((long, at) => view.setUint32(10 + at * 4, long, true));
	return bytes;
}
const rule = (spec: Pattern) => msgRecurrence(pattern(spec))?.rule;

describe('an Outlook recurrence pattern', () => {
	it('reads the example of the specification', () => {
		expect(msgRecurrence(fromHex(YEARLY))).toEqual({
			rule: 'FREQ=YEARLY;BYMONTH=4;BYMONTHDAY=19',
			exceptions: 1,
			dates: [
				{
					kind: 'changed',
					date: { date: new Date('2012-04-19T08:00:00Z'), floating: true },
					start: { date: new Date('2012-04-21T08:00:00Z'), floating: true },
					end: { date: new Date('2012-04-21T08:30:00Z'), floating: true },
				},
			],
		});
		// The same series ending by a date: read past the one changed date.
		const ending = fromHex(YEARLY);
		new DataView(ending.buffer).setUint32(26, 0x2021, true);
		new DataView(ending.buffer).setUint32(58, 0x0ce4d7a0, true);
		expect(msgRecurrence(ending)?.rule).toMatch(/;UNTIL=20120421$/);
	});

	it('lists the cancelled days, and none when the changed ones cannot be read', () => {
		const daily = pattern({ frequency: 0x200a, type: 0, period: 1440, deleted: 40 });
		const read = msgRecurrence(daily)!;
		expect(read.exceptions).toBe(40);
		expect(read.dates).toHaveLength(30);
		expect(read.dates![0]).toMatchObject({ kind: 'cancelled', date: { allDay: true } });
		// The example without its last part: one of the listed days was changed, not cancelled.
		const cut = msgRecurrence(fromHex(YEARLY).slice(0, 70));
		expect(cut).toMatchObject({ exceptions: 1 });
		expect(cut).not.toHaveProperty('dates');
	});

	it('names the zone of the dates, and shows days for an all-day series', () => {
		const bytes = fromHex(YEARLY);
		const shown = (options: Parameters<typeof msgRecurrence>[1]) =>
			describeDates(msgRecurrence(bytes, options)!.dates!, (when) => formatWhen(when, {}));
		expect(shown({ zone: '(UTC+01:00) Bern' })).toMatch(
			/8:00 AM is now .* 8:30 AM\. Times are in \(UTC\+01:00\) Bern\.$/,
		);
		const days = shown({ zone: 'Bern', allDay: true });
		expect(days).not.toMatch(/AM|Bern/);
		expect(days).toContain('April 19, 2012');
	});

	it('says that a changed subject or place cannot be read', () => {
		// The example with OverrideFlags for both, each two letters outside ASCII.
		const text = [3, 0, 2, 0, 0xe4, 0xf6];
		const bytes = Uint8Array.from([...fromHex(YEARLY).slice(0, 92), 0x11, 0, ...text, ...text]);
		const { dates } = msgRecurrence(bytes)!;
		expect(dates).toMatchObject([{ kind: 'changed', unread: ['summary', 'location'] }]);
		expect(dates![0]).not.toHaveProperty('summary');
		expect(describeDates(dates!, () => 'then')).toBe(
			'Changed: then is now then, its subject is changed, not shown here, its place is changed, not shown here.',
		);
	});

	it('gives each kind of pattern as a rule', () => {
		const daily = { frequency: 0x200a, type: 0 };
		expect(rule({ ...daily, period: 1440 })).toBe('FREQ=DAILY');
		expect(rule({ ...daily, period: 4320, end: 0x2022, count: 10 })).toBe(
			'FREQ=DAILY;INTERVAL=3;COUNT=10',
		);
		// "Every weekday" is stored as a weekly pattern of the daily kind.
		expect(rule({ frequency: 0x200a, type: 1, period: 1, detail: [0x3e] })).toBe(
			'FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR',
		);
		expect(
			rule({
				frequency: 0x200b,
				type: 1,
				period: 2,
				detail: [0x14],
				end: 0x2021,
				until: new Date('2026-12-31T00:00:00Z'),
			}),
		).toBe('FREQ=WEEKLY;INTERVAL=2;BYDAY=TU,TH;WKST=MO;UNTIL=20261231');
		const monthly = { frequency: 0x200c, period: 1 };
		expect(rule({ ...monthly, type: 2, detail: [15] })).toBe('FREQ=MONTHLY;BYMONTHDAY=15');
		expect(rule({ ...monthly, type: 2, detail: [31] })).toBe('FREQ=MONTHLY;BYMONTHDAY=-1');
		expect(rule({ ...monthly, type: 4, detail: [31] })).toBe('FREQ=MONTHLY;BYMONTHDAY=-1');
		expect(rule({ ...monthly, type: 3, detail: [0x04, 2] })).toBe('FREQ=MONTHLY;BYDAY=2TU');
		expect(rule({ ...monthly, type: 3, detail: [0x3e, 5] })).toBe(
			'FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1',
		);
		expect(rule({ frequency: 0x200d, type: 3, period: 12, detail: [0x02, 1] })).toBe(
			'FREQ=YEARLY;BYMONTH=3;BYDAY=1MO',
		);
	});

	it('leaves a pattern it does not convert, and damaged bytes, without a rule', () => {
		const monthly = { frequency: 0x200c, period: 1, type: 2, detail: [15] };
		expect(rule({ ...monthly, calendar: 6 })).toBeUndefined();
		expect(rule({ ...monthly, type: 0xa })).toBeUndefined();
		expect(rule({ ...monthly, detail: [0] })).toBeUndefined();
		expect(rule({ ...monthly, period: 0 })).toBeUndefined();
		expect(rule({ ...monthly, end: 7 })).toBeUndefined();
		expect(rule({ frequency: 0x200a, type: 0, period: 100 })).toBeUndefined();
		expect(rule({ frequency: 0x200b, type: 1, period: 1, detail: [0] })).toBeUndefined();
		const bytes = fromHex(YEARLY);
		for (let length = 0; length < 54; length++)
			expect(msgRecurrence(bytes.subarray(0, length))).toBeUndefined();
		// Four billion cancelled dates, declared in 26 more bytes.
		const huge = pattern({ frequency: 0x200a, type: 0, period: 1440 });
		new DataView(huge.buffer).setUint32(34, 0xffffffff, true);
		expect(msgRecurrence(huge)).toBeUndefined();
	});
});

/** A TZDEFINITION with one rule: the bias from UTC, then the changes as month and `nth` Sunday. */
function zone(bias: number, daylight = 0, summer?: [number, number], winter?: [number, number]) {
	const bytes = new Uint8Array(10 + 66);
	const view = new DataView(bytes.buffer);
	view.setUint8(0, 2);
	view.setUint8(1, 1);
	view.setUint16(2, 6, true);
	view.setUint16(4, 2, true);
	view.setUint16(8, 1, true);
	const at = 10;
	view.setUint16(at + 2, 62, true);
	view.setUint16(at + 4, 2, true);
	view.setInt32(at + 22, bias, true);
	view.setInt32(at + 30, daylight, true);
	[winter, summer].forEach((change, index) => {
		if (!change) return;
		view.setUint16(at + 34 + index * 16 + 2, change[0], true);
		view.setUint16(at + 34 + index * 16 + 6, change[1], true);
		view.setUint16(at + 34 + index * 16 + 8, 2, true);
	});
	return bytes;
}
/** US Eastern time: from the second Sunday of March to the first of November. */
const EASTERN = zone(300, -60, [3, 2], [11, 1]);

describe('the day of an all-day item', () => {
	it('is the local date its start is midnight of', () => {
		const day = (iso: string, definition: Uint8Array) =>
			msgAllDay(new Date(iso), definition)?.toISOString();
		expect(day('2026-01-15T05:00:00Z', EASTERN)).toBe('2026-01-15T00:00:00.000Z');
		expect(day('2026-07-04T04:00:00Z', EASTERN)).toBe('2026-07-04T00:00:00.000Z');
		// Either side of the change on 8 March 2026.
		expect(day('2026-03-08T05:00:00Z', EASTERN)).toBe('2026-03-08T00:00:00.000Z');
		expect(day('2026-03-09T04:00:00Z', EASTERN)).toBe('2026-03-09T00:00:00.000Z');
		// Sydney: summer spans the new year.
		const sydney = zone(-600, -60, [10, 1], [4, 1]);
		expect(day('2026-01-14T13:00:00Z', sydney)).toBe('2026-01-15T00:00:00.000Z');
		expect(day('2026-07-14T14:00:00Z', sydney)).toBe('2026-07-15T00:00:00.000Z');
		expect(day('2026-01-15T06:00:00Z', EASTERN)).toBeUndefined();
		for (let length = 0; length < 70; length++)
			expect(day('2026-01-15T05:00:00Z', EASTERN.subarray(0, length))).toBeUndefined();
	});
});

const START = new Date('2026-05-01T13:00:00Z');
const END = new Date('2026-05-01T14:00:00Z');
const NAMES: MsgSpec['names'] = [
	[APPOINTMENT_SET, 0x8208, 0x8001],
	[APPOINTMENT_SET, 0x820d, 0x8002],
	[APPOINTMENT_SET, 0x820e, 0x8003],
	[APPOINTMENT_SET, 0x8216, 0x8004],
	[APPOINTMENT_SET, 0x8217, 0x8005],
	[APPOINTMENT_SET, 0x8215, 0x8006],
	[APPOINTMENT_SET, 0x825e, 0x8007],
	[APPOINTMENT_SET, 0x8232, 0x8008],
	[APPOINTMENT_SET, 0x8223, 0x8009],
	[APPOINTMENT_SET, 0x8257, 0x800b],
	[APPOINTMENT_SET, 0x8250, 0x800c],
	[MEETING_SET, 0x0002, 0x800a],
];
const person = (name: string, type: number, flags = 1, status = 0): MsgProp[] => [
	{ id: 0x0c15, int: type },
	{ id: 0x3001, unicode: name },
	{ id: 0x39fe, unicode: `${name.toLowerCase()}@example.test` },
	{ id: 0x5ffd, int: flags },
	{ id: 0x5fff, int: status },
];
const item = (kind: string, props: MsgProp[], recipients: MsgProp[][] = []) =>
	parseMsg(
		buildMsg({
			props: [
				{ id: 0x001a, unicode: kind },
				{ id: 0x0037, unicode: 'Planning' },
				{ id: 0x0042, unicode: 'Ann' },
				{ id: 0x5d02, unicode: 'ann@example.test' },
				...props,
			],
			recipients,
			names: NAMES!,
		}),
	);

describe('an Outlook calendar item', () => {
	it('prints place, times, repetition, organizer and attendees like an invitation', () => {
		const message = item(
			'IPM.Appointment',
			[
				{ id: 0x8001, unicode: 'Room 4' },
				{ id: 0x8002, time: START },
				{ id: 0x8003, time: END },
				{ id: 0x8004, binary: fromHex(YEARLY) },
				{ id: 0x8005, int: 1 },
			],
			[
				person('Ann', 1, 3),
				person('Bob', 1, 1, 3),
				person('Cid', 2, 1, 4),
				person('Room', 3),
				person('Gone', 1, 0x21),
			],
		);
		const fields = Object.fromEntries(headerFields(message, { locale: 'en-US', timeZone: 'UTC' }));
		expect(fields).toMatchObject({
			'Where:': 'Room 4',
			'Repeats:': 'Every year on April 19',
			'Single dates:': expect.stringMatching(
				/^Changed: .*April 19, 2012.* 8:00 AM is now .*April 21, 2012, 8:00 \S 8:30 AM\. Times are in the meeting's own time zone\.$/,
			),
			'Organizer:': 'Ann <ann@example.test>',
			'Attendees:':
				'Bob <bob@example.test> (required, accepted); Cid <cid@example.test> (optional, declined); Room <room@example.test> (room or resource)',
		});
		expect(fields['When:']).toContain('May 1, 2026');
	});

	it('takes the place of a request, the answer of a response and a cancellation', () => {
		const request = item('IPM.Schedule.Meeting.Request', [{ id: 0x800a, unicode: 'Hall' }]);
		expect(request.calendar).toMatchObject({
			method: 'REQUEST',
			location: 'Hall',
			organizer: { name: 'Ann' },
		});
		const answer = item('IPM.Schedule.Meeting.Resp.Tent', [], [person('Bob', 1)]);
		expect(answer.calendar).toMatchObject({
			method: 'REPLY',
			organizer: { name: 'Bob' },
			attendees: [{ name: 'Ann', status: 'TENTATIVE' }],
		});
		expect(item('IPM.Schedule.Meeting.Canceled', []).calendar?.method).toBe('CANCEL');
	});

	it('prints the time that an answer proposes', () => {
		const when = (...props: MsgProp[]) =>
			new Map(
				headerFields(
					item('IPM.Schedule.Meeting.Resp.Tent', [
						{ id: 0x8002, time: START },
						{ id: 0x800b, bool: true },
						...props,
					]),
					{ locale: 'en-US', timeZone: 'UTC' },
				),
			).get('When:');
		expect(when({ id: 0x800c, time: new Date('2026-09-09T09:00:00Z') })).toMatch(
			/May 1, 2026.* \(new time proposed: .*September 9, 2026.*\)$/,
		);
		expect(when()).toMatch(/\(a new time is proposed, not shown here\)$/);
	});

	it('names no organizer for an appointment that is not a meeting', () => {
		expect(item('IPM.Appointment', []).calendar).toEqual({ summary: 'Planning' });
	});

	it('gives an all-day item its date, and its times when the zone does not say', () => {
		const props: MsgProp[] = [
			{ id: 0x8002, time: new Date('2026-07-04T04:00:00Z') },
			{ id: 0x8003, time: new Date('2026-07-05T04:00:00Z') },
			{ id: 0x8006, bool: true },
		];
		const day = item('IPM.Appointment', [...props, { id: 0x8007, binary: EASTERN }]);
		expect(day.calendar?.start).toEqual({
			date: new Date('2026-07-04T00:00:00Z'),
			floating: true,
			allDay: true,
		});
		expect(item('IPM.Appointment', props).calendar?.start).toEqual({
			date: new Date('2026-07-04T04:00:00Z'),
		});
	});

	it('says so when a repeating item has no pattern it can read', () => {
		const repeats = (...props: MsgProp[]) =>
			new Map(headerFields(item('IPM.Appointment', props), {})).get('Repeats:');
		expect(repeats({ id: 0x8009, bool: true })).toBe(
			'A repeating meeting whose pattern could not be read',
		);
		expect(
			repeats(
				{ id: 0x8004, binary: Uint8Array.of(1, 2, 3) },
				{ id: 0x8008, unicode: 'every Friday' },
			),
		).toBe('every Friday');
		expect(repeats({ id: 0x8009, bool: false })).toBeUndefined();
	});

	it('counts the attendees past the first 200', () => {
		const people = Array.from({ length: 230 }, (_, index) => person(`P${index}`, 1));
		const { calendar } = item('IPM.Appointment', [], people);
		expect(calendar?.attendees).toHaveLength(200);
		expect(calendar?.moreAttendees).toBe(30);
	});

	it('reads a damaged name table as no names', () => {
		const bytes = buildMsg({
			props: [
				{ id: 0x001a, unicode: 'IPM.Appointment' },
				{ id: 0x8001, unicode: 'Room 4' },
			],
			names: [['00'.repeat(3), 0x8208, 0x8001]],
		});
		expect(parseMsg(bytes).calendar).toEqual({});
	});
});
