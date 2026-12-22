// The meeting a message carries, as a summary for its header block: the meeting of an
// iCalendar part (RFC 5545 `text/calendar`, as invitations send it) or an Outlook item
// (`msg-calendar`), with its recurrence rule (put into words by `calendar-text`) and attendees.
// Alarms are not read. The single dates a series adds, changes or cancels and the further events of
// the part are kept up to a limit and counted past it.

import {
	MAX_DATES,
	MAX_EVENTS,
	type EmailOtherEvent,
	type EmailSeriesDate,
} from './calendar-dates';
import type { EmailAddress } from './model';

/** A start or end time. */
export interface EmailCalendarTime {
	date: Date;
	/**
	 * The time is a wall-clock time, kept in `date`'s UTC fields: floating, or in `zone` when that
	 * zone is not one the platform knows (a Windows zone name, say).
	 */
	floating?: boolean;
	zone?: string;
	/** A date without a time (an all-day event). */
	allDay?: boolean;
}

export interface EmailCalendarAttendee extends EmailAddress {
	role?: string | undefined;
	status?: string | undefined;
}

export interface EmailCalendarEvent {
	/** The iCalendar method: `REQUEST`, `CANCEL`, `REPLY`, `PUBLISH`... */
	method?: string;
	summary?: string;
	location?: string;
	organizer?: EmailAddress;
	/** The first 200 attendees. */
	attendees?: EmailCalendarAttendee[];
	/** How many attendees are past the ones kept. */
	moreAttendees?: number;
	/** The value of the first `RRULE`, as written, or an Outlook item's pattern as such a rule. */
	recurrence?: string;
	/**
	 * How an Outlook item that repeats describes its pattern itself, for a pattern `recurrence` cannot
	 * give; empty when it holds no description.
	 */
	recurrenceText?: string;
	/** How many dates the series adds, changes or cancels. */
	exceptions?: number;
	/** The first 30 of those dates that could be read. */
	dates?: EmailSeriesDate[];
	/** How many other events the calendar part holds that are not dates of this series. */
	moreEvents?: number;
	/** The first 20 of those events. */
	otherEvents?: EmailOtherEvent[];
	/** The other time an attendee's answer to an Outlook meeting proposes. */
	proposed?: { start?: EmailCalendarTime; end?: EmailCalendarTime };
	start?: EmailCalendarTime;
	end?: EmailCalendarTime;
}

/** The most of a calendar part read, and the longest value kept. */
const MAX_CALENDAR_CHARS = 1 << 20;
export const MAX_VALUE = 2000;
export const MAX_ATTENDEES = 200;

const unescape = (value: string) =>
	value.replace(/\\([nN,;\\])/g, (_, char: string) => (char === 'n' || char === 'N' ? '\n' : char));

/** The offset of `zone` from UTC at `utc`, in milliseconds, or `undefined` for an unknown zone. */
function zoneOffset(utc: number, zone: string): number | undefined {
	try {
		const parts = new Intl.DateTimeFormat('en-US', {
			timeZone: zone,
			hourCycle: 'h23',
			year: 'numeric',
			month: 'numeric',
			day: 'numeric',
			hour: 'numeric',
			minute: 'numeric',
			second: 'numeric',
		}).formatToParts(new Date(utc));
		const get = (type: string) => Number(parts.find((part) => part.type === type)?.value);
		const wall = Date.UTC(
			get('year'),
			get('month') - 1,
			get('day'),
			get('hour'),
			get('minute'),
			get('second'),
		);
		return Number.isFinite(wall) ? wall - utc : undefined;
	} catch {
		return undefined;
	}
}

/** A `DATE` or `DATE-TIME` value with its `TZID`. */
export function calendarTime(value: string, zone?: string): EmailCalendarTime | undefined {
	const match = /^(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})(Z)?)?$/.exec(value.trim());
	if (!match) return undefined;
	const [, y, mo, d, h, mi, s, utc] = match;
	const wall = Date.UTC(
		Number(y),
		Number(mo) - 1,
		Number(d),
		Number(h ?? 0),
		Number(mi ?? 0),
		Number(s ?? 0),
	);
	if (!Number.isFinite(wall)) return undefined;
	if (h === undefined) return { date: new Date(wall), floating: true, allDay: true };
	if (utc) return { date: new Date(wall) };
	if (zone) {
		// The instant whose wall-clock time in `zone` is `wall` (refined once across a DST change).
		const first = zoneOffset(wall, zone);
		if (first !== undefined) {
			const second = zoneOffset(wall - first, zone) ?? first;
			return { date: new Date(wall - second) };
		}
		return { date: new Date(wall), floating: true, zone };
	}
	return { date: new Date(wall), floating: true };
}

/** A content line's name, parameters and value (`NAME;P=V;Q="x:y":value`). */
function contentLine(line: string) {
	let quote = false;
	let colon = -1;
	for (let index = 0; index < line.length; index++) {
		const char = line[index];
		if (char === '"') quote = !quote;
		else if (char === ':' && !quote) {
			colon = index;
			break;
		}
	}
	if (colon <= 0) return undefined;
	const [name = '', ...rest] = line.slice(0, colon).split(';');
	const params = new Map<string, string>();
	for (const param of rest.slice(0, 16)) {
		const equals = param.indexOf('=');
		if (equals > 0)
			params.set(
				param.slice(0, equals).toUpperCase(),
				param.slice(equals + 1).replace(/^"|"$/g, ''),
			);
	}
	return { name: name.toUpperCase(), params, value: line.slice(colon + 1).slice(0, MAX_VALUE) };
}

interface ReadEvent {
	event: EmailCalendarEvent;
	/** The date of a series this event stands for (`RECURRENCE-ID`). */
	single?: { value: string; zone: string | undefined };
	cancelled?: boolean;
}

/** An event's times, name and place, the last two only where they differ from `series`. */
function outline(event: EmailCalendarEvent, series?: EmailCalendarEvent): EmailOtherEvent {
	const { start, end, summary, location } = event;
	return {
		...(start && { start }),
		...(end && { end }),
		...(summary && summary !== series?.summary && { summary }),
		...(location && location !== series?.location && { location }),
	};
}

/** The meeting of an iCalendar text, with a count of its other events, or `undefined` for none. */
export function parseCalendar(text: string): EmailCalendarEvent | undefined {
	const lines = text
		.slice(0, MAX_CALENDAR_CHARS)
		.replace(/\r?\n[ \t]/g, '')
		.split(/\r?\n/);
	let event: EmailCalendarEvent = {};
	const events: ReadEvent[] = [];
	let method: string | undefined;
	let depth = 0;
	let inEvent = false;
	let eventDepth = 0;
	for (const line of lines) {
		const parsed = contentLine(line);
		if (!parsed) continue;
		const { name, params, value } = parsed;
		if (name === 'BEGIN') {
			depth++;
			if (value.trim().toUpperCase() === 'VEVENT' && !inEvent) {
				[inEvent, eventDepth] = [true, depth];
				event = {};
				events.push({ event });
			}
			continue;
		}
		if (name === 'END') {
			depth--;
			if (value.trim().toUpperCase() === 'VEVENT') inEvent = false;
			continue;
		}
		if (name === 'METHOD' && depth === 1) method = value.trim().toUpperCase().slice(0, 32);
		// An alarm inside the event has its own summary and attendees.
		if (!inEvent || depth > eventDepth) continue;
		// One that also stands for all later dates is counted, not listed as a single date.
		if (name === 'RECURRENCE-ID')
			events.at(-1)!.single = {
				value: params.has('RANGE') ? '' : value,
				zone: params.get('TZID'),
			};
		else if (name === 'STATUS')
			events.at(-1)!.cancelled = value.trim().toUpperCase() === 'CANCELLED';
		else if (name === 'SUMMARY') event.summary = unescape(value).trim();
		else if (name === 'LOCATION') event.location = unescape(value).trim();
		else if (name === 'DTSTART' || name === 'DTEND') {
			const time = calendarTime(value, params.get('TZID'));
			if (time) event[name === 'DTSTART' ? 'start' : 'end'] = time;
		} else if (name === 'RRULE') event.recurrence ??= value.trim();
		else if (name === 'EXDATE' || name === 'RDATE') {
			const values = value.split(',');
			event.exceptions = (event.exceptions ?? 0) + values.length;
			const dates = (event.dates ??= []);
			for (const item of values.slice(0, MAX_DATES - dates.length)) {
				// An added date may be a period: its start, then its end or length.
				const date = calendarTime(item.split('/')[0]!, params.get('TZID'));
				if (date) dates.push({ kind: name === 'EXDATE' ? 'cancelled' : 'added', date });
			}
		} else if (name === 'ORGANIZER' || name === 'ATTENDEE') {
			const address = value.replace(/^mailto:/i, '').trim();
			const cn = params.get('CN');
			const person = { ...(cn && { name: cn }), ...(address && { address }) };
			if (name === 'ORGANIZER') event.organizer = person;
			else if ((event.attendees ??= []).length >= MAX_ATTENDEES)
				event.moreAttendees = (event.moreAttendees ?? 0) + 1;
			else
				event.attendees.push({
					...person,
					role: params.get('ROLE'),
					status: params.get('PARTSTAT'),
				});
		}
	}
	const main = (events.find((found) => !found.single) ?? events[0])?.event;
	if (!main) return undefined;
	const further = events.filter((found) => found.event !== main);
	// Changed dates of a series belong to it; anything else is a meeting of its own.
	const singles = main.recurrence ? further.filter((found) => found.single) : [];
	if (singles.length) {
		main.exceptions = (main.exceptions ?? 0) + singles.length;
		const dates = (main.dates ??= []);
		for (const { event: changed, single, cancelled } of singles) {
			if (dates.length >= MAX_DATES) break;
			const date = calendarTime(single!.value, single!.zone);
			if (!date) continue;
			if (cancelled || method === 'CANCEL') dates.push({ kind: 'cancelled', date });
			else dates.push({ kind: 'changed', date, ...outline(changed, main) });
		}
	}
	if (!main.dates?.length) delete main.dates;
	const others = main.recurrence ? further.filter((found) => !found.single) : further;
	if (others.length) {
		main.moreEvents = others.length;
		main.otherEvents = others.slice(0, MAX_EVENTS).map((other) => ({
			...outline(other.event),
			...((other.cancelled || method === 'CANCEL') && { cancelled: true as const }),
		}));
	}
	return method ? { method, ...main } : main;
}
