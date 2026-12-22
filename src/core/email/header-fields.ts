// The fields of Outlook's memo-style header block, shared by the PDF and HTML exports.

import type { EmailCalendarEvent, EmailCalendarTime } from './calendar';
import { describeDates, describeEvents } from './calendar-dates';
import { describeAttendees, describeRepeats } from './calendar-text';
import type { EmailAddress, EmailAttachment, EmailMessage } from './model';
import type { EmailPdfLabels } from './pdf-export';
import { oneLine } from './trim';

export const DEFAULT_LABELS: EmailPdfLabels = {
	from: 'From:',
	sent: 'Sent:',
	to: 'To:',
	cc: 'Cc:',
	bcc: 'Bcc:',
	subject: 'Subject:',
	when: 'When:',
	location: 'Where:',
	repeats: 'Repeats:',
	changes: 'Single dates:',
	others: 'Other events:',
	organizer: 'Organizer:',
	attendees: 'Attendees:',
	attachments: 'Attachments:',
	note: 'Note:',
	appended: 'Attached files',
};

/** The most characters of a name, and of a longer value such as a subject, that are printed. */
const MAX_NAME = 200;
const MAX_VALUE = 1000;

/** The name of an attached file as it is printed. */
export const shownName = (name: string): string => oneLine(name, MAX_NAME) || 'unnamed';

export function formatAddress(person: EmailAddress): string {
	const name = oneLine(person.name ?? '', MAX_NAME);
	const address = oneLine(person.address ?? '', 320);
	return name && address && name !== address ? `${name} <${address}>` : name || address;
}

export function formatSent(date: Date, options: { locale?: string; timeZone?: string }): string {
	try {
		return new Intl.DateTimeFormat(options.locale ?? 'en-US', {
			dateStyle: 'full',
			timeStyle: 'short',
			...(options.timeZone && { timeZone: options.timeZone }),
		}).format(date);
	} catch {
		return date.toISOString();
	}
}

/** Spaces some runtimes put in dates (thin, narrow no-break) that standard PDF fonts lack. */
const plainSpaces = (text: string) => text.replace(/[\u2009\u202f]/g, ' ');

/** When a meeting is: its start and end, a range on one line, in the zone it was written in. */
export function formatWhen(
	event: Pick<EmailCalendarEvent, 'start' | 'end'>,
	options: { locale?: string; timeZone?: string },
): string {
	const { start } = event;
	if (!start) return '';
	const format = (time: EmailCalendarTime) => {
		const zone = time.floating ? 'UTC' : options.timeZone;
		return new Intl.DateTimeFormat(options.locale ?? 'en-US', {
			dateStyle: 'full',
			...(!time.allDay && { timeStyle: 'short' }),
			...(zone && { timeZone: zone }),
		});
	};
	// An all-day event ends at the start of the day after its last one.
	const shown = (time: EmailCalendarTime) =>
		time.allDay ? new Date(time.date.getTime() - 86_400_000) : time.date;
	try {
		const formatter = format(start);
		const end = event.end;
		let text: string;
		if (!end || shown(end) < start.date) text = formatter.format(start.date);
		else if (!!end.floating === !!start.floating && !!end.allDay === !!start.allDay)
			text = formatter.formatRange(start.date, shown(end));
		else text = `${formatter.format(start.date)} - ${format(end).format(shown(end))}`;
		if (start.floating && start.zone) text += ` (${oneLine(start.zone, 64)})`;
		return plainSpaces(text);
	} catch {
		return start.date.toISOString();
	}
}

const NOTICES = {
	signed: 'Digitally signed; the signature was not checked.',
	encrypted: 'Holds encrypted content, which was not decrypted and is not shown.',
	unreadable: 'Holds signed or protected content that could not be read and is not shown.',
};

/** What the page has to say about content that is not shown, or shown unchecked. */
export function describeNotices({ notices = [], calendar }: EmailMessage): string {
	const objects = notices.filter((notice) => notice.kind === 'ole-object');
	const text = notices.flatMap(({ kind }) => (kind === 'ole-object' ? [] : [NOTICES[kind]]));
	if (objects.length)
		text.push(
			`Embedded objects are not shown: ${objects.map(({ name }) => shownName(name ?? '')).join('; ')}.`,
		);
	const more = (calendar?.moreEvents ?? 0) - (calendar?.otherEvents?.length ?? 0);
	if (more > 0)
		text.push(`The invitation holds ${more} more event${more === 1 ? '' : 's'}, not shown here.`);
	return text.join(' ');
}

/** The time of a meeting, and the other one an attendee proposes. */
function describeWhen(event: EmailCalendarEvent, options: HeaderOptions): string {
	const when = formatWhen(event, options);
	if (!event.proposed) return when;
	const proposed = formatWhen(event.proposed, options);
	const note = proposed
		? `new time proposed: ${proposed}`
		: 'a new time is proposed, not shown here';
	return when ? `${when} (${note})` : note;
}

export interface HeaderOptions {
	labels?: Partial<EmailPdfLabels>;
	locale?: string;
	timeZone?: string;
	includeBcc?: boolean;
}

/**
 * The header block's label and value pairs, in order, empty fields left out. `listed` are the
 * attachments that the body does not show.
 */
export function headerFields(
	message: EmailMessage,
	options: HeaderOptions,
	listed: readonly EmailAttachment[] = message.attachments.filter(({ inline }) => !inline),
): [string, string][] {
	const labels = { ...DEFAULT_LABELS, ...options.labels };
	const list = (addresses: readonly EmailAddress[]) => addresses.map(formatAddress).join('; ');
	const when = (time: Pick<EmailCalendarEvent, 'start' | 'end'>) => formatWhen(time, options);
	const authors = message.authors ?? (message.from ? [message.from] : []);
	const fields: [string, string][] = [
		[labels.from, list(authors)],
		[labels.sent, message.date ? formatSent(message.date, options) : ''],
		[labels.to, list(message.to)],
		[labels.cc, list(message.cc)],
		[labels.bcc, options.includeBcc ? list(message.bcc) : ''],
		[labels.subject, oneLine(message.subject, MAX_VALUE)],
		[labels.when, message.calendar ? describeWhen(message.calendar, options) : ''],
		[labels.location, oneLine(message.calendar?.location ?? '', MAX_VALUE)],
		[
			labels.repeats,
			message.calendar ? oneLine(describeRepeats(message.calendar, options.locale), MAX_VALUE) : '',
		],
		[labels.changes, describeDates(message.calendar?.dates ?? [], when)],
		[
			labels.organizer,
			message.calendar?.organizer ? formatAddress(message.calendar.organizer) : '',
		],
		[
			labels.attendees,
			message.calendar?.attendees
				? describeAttendees(
						message.calendar.attendees,
						formatAddress,
						message.calendar.moreAttendees,
					)
				: '',
		],
		[labels.others, describeEvents(message.calendar?.otherEvents ?? [], when)],
		[labels.attachments, listed.map(({ name }) => shownName(name)).join('; ')],
		[labels.note, describeNotices(message)],
	];
	return fields.filter(([, value]) => value);
}
