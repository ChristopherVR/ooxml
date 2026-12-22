// An invitation's recurrence rule and attendees in words, for the summary printed above a meeting.
// A rule is described only when every part of it is one of the common forms (RFC 5545 `RRULE`:
// FREQ, INTERVAL, COUNT, UNTIL, BYDAY, BYSETPOS, BYMONTHDAY and, for a yearly rule, BYMONTH). Any
// other rule is shown as written, never guessed at. The text comes from a stranger: values are matched
// with anchored patterns, counts are bounded and nothing is evaluated.

import type { EmailCalendarAttendee, EmailCalendarEvent } from './calendar';

const DAYS = ['MO', 'TU', 'WE', 'TH', 'FR', 'SA', 'SU'];
const UNITS: Readonly<Record<string, string>> = {
	DAILY: 'day',
	WEEKLY: 'week',
	MONTHLY: 'month',
	YEARLY: 'year',
};
const ORDINALS: Readonly<Record<string, string>> = {
	'1': 'first',
	'2': 'second',
	'3': 'third',
	'4': 'fourth',
	'5': 'fifth',
	'-1': 'last',
};
const KEYS = new Set([
	'FREQ',
	'INTERVAL',
	'COUNT',
	'UNTIL',
	'BYDAY',
	'BYMONTHDAY',
	'BYMONTH',
	'BYSETPOS',
	'WKST',
]);
const MAX_RULE = 500;

/** `Monday` for `MO`, in the reader's language (2024-01-01 was a Monday). */
const weekday = (code: string, locale?: string) =>
	new Intl.DateTimeFormat(locale, { weekday: 'long', timeZone: 'UTC' }).format(
		new Date(Date.UTC(2024, 0, 1 + DAYS.indexOf(code))),
	);

const month = (number: number, locale?: string) =>
	new Intl.DateTimeFormat(locale, { month: 'long', timeZone: 'UTC' }).format(
		new Date(Date.UTC(2024, number - 1, 1)),
	);

/** The numbers of a list (`1,15`) from 1 to `max`, or `undefined` when one is not. */
function numbers(value: string, max: number): number[] | undefined {
	const items = value.split(',').map((item) => (/^\d{1,2}$/.test(item) ? Number(item) : NaN));
	return items.every((item) => item && item <= max) ? items : undefined;
}

const list = (items: readonly string[]) =>
	items.length > 1 ? `${items.slice(0, -1).join(', ')} and ${items.at(-1)}` : (items[0] ?? '');

const DAY_SETS: Readonly<Record<string, string>> = {
	'MO,TU,WE,TH,FR': 'weekday',
	'SA,SU': 'weekend day',
	'MO,TU,WE,TH,FR,SA,SU': 'day',
};

/** `the first weekday` or `the last Monday or Friday`: BYDAY with one BYSETPOS. */
function setPosition(days: readonly string[], place: string, locale?: string): string | undefined {
	const ordinal = ORDINALS[place];
	const sorted = DAYS.filter((day) => days.includes(day));
	if (!ordinal || !sorted.length || sorted.length !== days.length) return undefined;
	const names = sorted.map((day) => weekday(day, locale));
	return `the ${ordinal} ${DAY_SETS[sorted.join()] ?? names.join(' or ')}`;
}

/** The rule in words, or `undefined` when it is not one of the forms described. */
function describeRule(rule: string, locale?: string): string | undefined {
	const parts = new Map<string, string>();
	for (const part of rule.split(';')) {
		const at = part.indexOf('=');
		const key = part.slice(0, at).toUpperCase();
		if (at < 1 || !KEYS.has(key) || parts.has(key)) return undefined;
		parts.set(key, part.slice(at + 1));
	}
	const unit = UNITS[(parts.get('FREQ') ?? '').toUpperCase()];
	const every = parts.get('INTERVAL') ?? '1';
	if (!unit || !/^\d{1,3}$/.test(every) || !Number(every)) return undefined;
	let text = Number(every) > 1 ? `Every ${every} ${unit}s` : `Every ${unit}`;
	const days = (parts.get('BYDAY')?.toUpperCase().split(',') ?? []).map((day) =>
		/^(-1|[1-5])?(MO|TU|WE|TH|FR|SA|SU)$/.exec(day),
	);
	// Day -1 is the month's last.
	const lastDay = parts.get('BYMONTHDAY') === '-1';
	const monthDays =
		parts.has('BYMONTHDAY') && !lastDay ? numbers(parts.get('BYMONTHDAY')!, 31) : [];
	const months = parts.has('BYMONTH') ? numbers(parts.get('BYMONTH')!, 12) : [];
	if (days.includes(null) || !monthDays || !months) return undefined;
	const named = days.map((day) => {
		const name = weekday(day![2]!, locale);
		return day![1] ? `the ${ORDINALS[day![1]]} ${name}` : name;
	});
	const ordinals = days.filter((day) => day![1]).length;
	const place = parts.get('BYSETPOS');
	const inMonth =
		unit === 'month' ? '' : months.length === 1 ? ` of ${month(months[0]!, locale)}` : undefined;
	if (lastDay || place !== undefined || (unit === 'year' && days.length)) {
		// One day found within a month, or within the one month of a yearly rule.
		if (!(unit === 'month' ? !months.length : unit === 'year' && inMonth)) return undefined;
		let day: string | undefined;
		if (lastDay) day = days.length || place !== undefined ? undefined : 'the last day';
		else if (monthDays.length) return undefined;
		else if (place === undefined) day = ordinals === days.length ? list(named) : undefined;
		else if (!ordinals)
			day = setPosition(
				days.map((item) => item![2]!),
				place,
				locale,
			);
		if (!day) return undefined;
		text += ` on ${day}${inMonth}`;
	} else if (unit === 'week' && !ordinals && !monthDays.length && !months.length) {
		if (named.length) text += ` on ${list(named)}`;
	} else if (unit === 'month' && !months.length && !monthDays.length && days.length === ordinals) {
		if (named.length) text += ` on ${list(named)}`;
	} else if (unit === 'month' && !months.length && !days.length && monthDays.length) {
		text += ` on day ${list(monthDays.map(String))}`;
	} else if (
		unit === 'year' &&
		!days.length &&
		months.length === monthDays.length &&
		months.length <= 1
	) {
		if (months[0]) text += ` on ${month(months[0], locale)} ${monthDays[0]}`;
	} else if (unit !== 'day' || days.length || monthDays.length || months.length) return undefined;
	const count = parts.get('COUNT');
	if (count !== undefined) {
		if (!/^\d{1,4}$/.test(count) || !Number(count)) return undefined;
		text += `, ${count} time${count === '1' ? '' : 's'}`;
	}
	const until = parts.get('UNTIL');
	if (until !== undefined) {
		const date = /^(\d{4})(\d{2})(\d{2})(?:T\d{6}(Z)?)?$/.exec(until);
		if (!date || count !== undefined) return undefined;
		// A UTC end can fall on another day where the meeting is.
		text += `, until ${date[1]}-${date[2]}-${date[3]}${date[4] ? ' (UTC)' : ''}`;
	}
	return text;
}

/** What an invitation's `RRULE` says; a rule not described is printed as written, and says so. */
export function describeRecurrence(rule: string, locale?: string): string {
	const text = rule.length > MAX_RULE ? undefined : describeRule(rule.trim(), locale);
	return text ?? `A repeating rule not described here (${rule.slice(0, 120)})`;
}

/** How often a meeting repeats, with a note of the single dates that are not listed. */
export function describeRepeats(event: EmailCalendarEvent, locale?: string): string {
	const { recurrence, recurrenceText } = event;
	const exceptions = (event.exceptions ?? 0) - (event.dates?.length ?? 0);
	let text = '';
	if (recurrence) text = describeRecurrence(recurrence, locale);
	else if (recurrenceText !== undefined)
		text = recurrenceText || 'A repeating meeting whose pattern could not be read';
	if (!text || exceptions < 1) return text;
	const more = event.dates ? ' more' : '';
	return `${text} (${exceptions}${more} date${exceptions === 1 ? ' is' : 's are'} added, changed or cancelled, not listed here)`;
}

const ROLES: Readonly<Record<string, string>> = {
	CHAIR: 'chair',
	'REQ-PARTICIPANT': 'required',
	'OPT-PARTICIPANT': 'optional',
	'NON-PARTICIPANT': 'for information',
	RESOURCE: 'room or resource',
};
const STATUSES: Readonly<Record<string, string>> = {
	ACCEPTED: 'accepted',
	DECLINED: 'declined',
	TENTATIVE: 'tentative',
	'NEEDS-ACTION': 'no reply',
	DELEGATED: 'delegated',
};

/** `Bob <bob@example.test> (required, accepted)`, each attendee after the other. */
export function describeAttendees(
	attendees: readonly EmailCalendarAttendee[],
	format: (attendee: EmailCalendarAttendee) => string,
	more = 0,
): string {
	const listed = attendees
		.map((attendee) => {
			const notes = [
				ROLES[attendee.role?.toUpperCase() ?? ''],
				STATUSES[attendee.status?.toUpperCase() ?? ''],
			].filter(Boolean);
			return format(attendee) + (notes.length ? ` (${notes.join(', ')})` : '');
		})
		.filter((text) => text.trim());
	if (more) listed.push(`and ${more} more`);
	return listed.join('; ');
}
