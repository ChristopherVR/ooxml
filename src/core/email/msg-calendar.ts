// The meeting of an Outlook appointment, meeting request or answer ([MS-OXOCAL]): its place, times,
// repetition, organizer and attendees, as an invitation's `text/calendar` part gives them. Most are
// named properties, whose ids each file maps in one storage ([MS-OXMSG] 2.2.3).

import {
	MAX_ATTENDEES,
	MAX_VALUE,
	type EmailCalendarAttendee,
	type EmailCalendarEvent,
	type EmailCalendarTime,
} from './calendar';
import type { EmailMessage } from './model';
import type { MsgProperties } from './msg-properties';
import { msgRecurrence } from './msg-recurrence';
import { msgAllDay } from './msg-time-zone';

/** The property sets of [MS-OXPROPS] 1.3.2 read here, as their GUIDs are stored. */
const APPOINTMENT = '0220060000000000c000000000000046';
const MEETING = '90dad86e0b451b1098da00aa003f1305';

/** Property ids of the numeric named properties of those sets, by `<set>:<id in the set>`. */
export type MsgNames = ReadonlyMap<string, number>;

/** Read the mapping from the storage `__nameid_version1.0`. */
export function msgNames(storage: MsgProperties): MsgNames {
	const names = new Map<string, number>();
	const guids = storage.binary(0x0002);
	const entries = storage.binary(0x0003);
	if (!guids || !entries) return names;
	const view = new DataView(entries.buffer, entries.byteOffset, entries.byteLength);
	for (let at = 0; at + 8 <= entries.length && at < 8 * 0x8000; at += 8) {
		const kind = view.getUint16(at + 4, true);
		// Sets 1 and 2 are predefined; the stream holds the others from 3. An odd kind is a string name.
		const guid = ((kind >> 1) - 3) * 16;
		if (kind & 1 || guid < 0) continue;
		const set = Array.from(guids.subarray(guid, guid + 16), (byte) =>
			byte.toString(16).padStart(2, '0'),
		).join('');
		const key = `${set}:${view.getUint32(at, true)}`;
		if ((set === APPOINTMENT || set === MEETING) && !names.has(key))
			names.set(key, 0x8000 + view.getUint16(at + 6, true));
	}
	return names;
}

/** A recipient of the item, with what it says of an attendee. */
export interface MsgRecipient extends EmailCalendarAttendee {
	/** `PidTagRecipientFlags`: 2 the organizer, 0x20 left out of the meeting. */
	flags: number;
}

const ROLES = ['', 'REQ-PARTICIPANT', 'OPT-PARTICIPANT', 'RESOURCE'];
const STATUSES = ['', '', 'TENTATIVE', 'ACCEPTED', 'DECLINED'];
const ANSWERS: Readonly<Record<string, string>> = {
	pos: 'ACCEPTED',
	neg: 'DECLINED',
	tent: 'TENTATIVE',
};

/** A recipient's part in the meeting: `PidTagRecipientType`, `PidTagRecipientTrackStatus`. */
export function msgAttendee(recipient: MsgProperties, kind: number) {
	const role = ROLES[kind];
	const status = STATUSES[recipient.int(0x5fff) ?? 0];
	return {
		...(role && { role }),
		...(status && { status }),
		flags: recipient.int(0x5ffd) ?? 0,
	};
}

export function msgCalendar(
	props: MsgProperties,
	names: MsgNames,
	message: EmailMessage,
	recipients: readonly MsgRecipient[],
): EmailCalendarEvent | undefined {
	const kind = /^IPM\.(?:Appointment|Schedule\.Meeting\.?(\w*)\.?(\w*))/i.exec(
		props.string(0x001a) ?? '',
	);
	if (!kind) return undefined;
	// An unmapped name reads as property 0, which no message has.
	const id = (lid: number, set = APPOINTMENT) => names.get(`${set}:${lid}`) ?? 0;
	const flag = (lid: number, set?: string) => ((props.int(id(lid, set)) ?? 0) & 0xffff) !== 0;
	const event: EmailCalendarEvent = {};
	const type = kind[1]?.toLowerCase();
	const method = { request: 'REQUEST', canceled: 'CANCEL', resp: 'REPLY' }[type ?? ''];
	if (method) event.method = method;
	if (message.subject) event.summary = message.subject;
	const location = (props.string(id(0x8208)) ?? props.string(id(2, MEETING)))?.trim();
	if (location) event.location = location.slice(0, MAX_VALUE);

	const start = props.time(id(0x820d)) ?? props.time(0x0060);
	const end = props.time(id(0x820e)) ?? props.time(0x0061);
	const zone = flag(0x8215) ? (props.binary(id(0x825e)) ?? props.binary(id(0x8260))) : undefined;
	const firstDay = start && msgAllDay(start, zone);
	const lastDay = end && msgAllDay(end, zone);
	const time = (date: Date, day: Date | undefined): EmailCalendarTime =>
		firstDay && lastDay && day ? { date: day, floating: true, allDay: true } : { date };
	if (start) event.start = time(start, firstDay);
	if (end) event.end = time(end, lastDay);
	// PidLidAppointmentCounterProposal, PidLidAppointmentProposedStartWhole and ...EndWhole.
	if (flag(0x8257)) {
		const [from, to] = [props.time(id(0x8250)), props.time(id(0x8251))];
		event.proposed = { ...(from && { start: { date: from } }), ...(to && { end: { date: to } }) };
	}

	const pattern = props.binary(id(0x8216));
	// PidLidTimeZoneDescription; PidLidAppointmentSubType without a zone still is a whole day.
	const recurrence =
		pattern &&
		msgRecurrence(pattern, {
			zone: props.string(id(0x8234))?.trim().slice(0, 64) || "the meeting's own time zone",
			allDay: flag(0x8215),
		});
	if (recurrence) {
		event.recurrence = recurrence.rule;
		if (recurrence.exceptions) event.exceptions = recurrence.exceptions;
		if (recurrence.dates) event.dates = recurrence.dates;
	}
	// The pattern in the sender's own words; one date of a series does not repeat.
	const repeats = pattern || flag(0x8223) || (flag(5, MEETING) && !flag(10, MEETING));
	if (repeats) event.recurrenceText = props.string(id(0x8232))?.trim().slice(0, MAX_VALUE) ?? '';

	const answer = ANSWERS[kind[2]?.toLowerCase() ?? ''];
	const sender = message.from;
	if (method === 'REPLY') {
		// An answer goes from one attendee to the organizer.
		if (message.to[0]) event.organizer = message.to[0];
		if (sender) event.attendees = [{ ...sender, ...(answer && { status: answer }) }];
		return event;
	}
	const attendees: EmailCalendarAttendee[] = [];
	for (const { flags, ...person } of recipients) {
		const { role: _role, status: _status, ...organizer } = person;
		if (flags & 2) event.organizer ??= organizer;
		else if (!(flags & 0x20)) attendees.push(person);
	}
	// PidLidAppointmentStateFlags bit 1: a meeting, not an appointment of the owner alone.
	if (sender && (method || (props.int(id(0x8217)) ?? 0) & 1)) event.organizer ??= sender;
	if (attendees.length) event.attendees = attendees.slice(0, MAX_ATTENDEES);
	if (attendees.length > MAX_ATTENDEES) event.moreAttendees = attendees.length - MAX_ATTENDEES;
	return event;
}
