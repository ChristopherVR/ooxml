// The single dates a series adds, changes or cancels, and the further events of an invitation, in
// words for the header block. Both lists are bounded where they are read (`MAX_DATES`, `MAX_EVENTS`).

import type { EmailCalendarEvent, EmailCalendarTime } from './calendar';
import { oneLine } from './trim';

/** The most single dates and further events kept; the rest is counted. */
export const MAX_DATES = 30;
export const MAX_EVENTS = 20;

/** One date that does not follow the series. */
export interface EmailSeriesDate {
	kind: 'added' | 'cancelled' | 'changed';
	/** The date the series gives; for an added one, its own. */
	date: EmailCalendarTime;
	/** For a changed date, what the meeting is then, where that is given. */
	start?: EmailCalendarTime;
	end?: EmailCalendarTime;
	summary?: string;
	location?: string;
	/** What is changed too, but could not be read. */
	unread?: ('summary' | 'location')[];
}

/** One further event of an invitation. */
export interface EmailOtherEvent extends Pick<
	EmailCalendarEvent,
	'summary' | 'location' | 'start' | 'end'
> {
	cancelled?: true;
}

/** Writes a time range, as `formatWhen` does. */
type FormatWhen = (when: Pick<EmailCalendarEvent, 'start' | 'end'>) => string;

const MAX_TEXT = 200;

const place = (event: EmailOtherEvent) =>
	[oneLine(event.summary ?? '', MAX_TEXT), oneLine(event.location ?? '', MAX_TEXT)]
		.filter(Boolean)
		.join(', ');

const UNREAD = {
	summary: 'its subject is changed, not shown here',
	location: 'its place is changed, not shown here',
};

/** The one time zone all times of `dates` name, if they do. */
function commonZone(dates: readonly EmailSeriesDate[]): string | undefined {
	const zones = new Set(
		dates.flatMap(({ date, start, end }) =>
			[date, start, end].flatMap((time) => (time && !time.allDay ? [time.zone] : [])),
		),
	);
	return zones.size === 1 ? [...zones][0] : undefined;
}

/**
 * The cancelled, added and changed dates of a series, one sentence for each kind, and one for the
 * time zone they share.
 */
export function describeDates(dates: readonly EmailSeriesDate[], format: FormatWhen): string {
	const zone = commonZone(dates);
	const bare = ({ zone: _zone, ...time }: EmailCalendarTime): EmailCalendarTime => time;
	const when: FormatWhen = zone
		? ({ start, end }) =>
				format({ ...(start && { start: bare(start) }), ...(end && { end: bare(end) }) })
		: format;
	const of = (kind: EmailSeriesDate['kind']) => dates.filter((date) => date.kind === kind);
	const days = (kind: EmailSeriesDate['kind']) => of(kind).map(({ date }) => when({ start: date }));
	const changed = of('changed').map((item) => {
		const { start, end } = item;
		const now = start ? when({ start, ...(end && { end }) }) : '';
		const unread = item.unread?.map((part) => UNREAD[part]) ?? [];
		const text = [now, place(item), ...unread].filter(Boolean).join(', ');
		return `${when({ start: item.date })}${text ? ` is now ${text}` : ' (not said how)'}`;
	});
	return [
		['Cancelled', days('cancelled')] as const,
		['Added', days('added')] as const,
		['Changed', changed] as const,
	]
		.flatMap(([label, texts]) => (texts.length ? [`${label}: ${texts.join('; ')}.`] : []))
		.concat(zone ? [`Times are in ${oneLine(zone, 64)}.`] : [])
		.join(' ');
}

/** The further events of an invitation, one after the other. */
export function describeEvents(events: readonly EmailOtherEvent[], when: FormatWhen): string {
	return events
		.map((event) => {
			const text = [place(event) || 'Unnamed event', when(event)].filter(Boolean).join(': ');
			return event.cancelled ? `${text} (cancelled)` : text;
		})
		.join('; ');
}
