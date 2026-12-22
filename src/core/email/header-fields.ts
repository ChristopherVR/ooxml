// The fields of Outlook's memo-style header block, shared by the PDF and HTML exports.

import type { EmailCalendarEvent, EmailCalendarTime } from './calendar';
import { describeAttendees, describeRepeats } from './calendar-text';
import type { EmailAddress, EmailMessage } from './model';
import type { EmailPdfLabels } from './pdf-export';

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
	organizer: 'Organizer:',
	attendees: 'Attendees:',
	attachments: 'Attachments:',
	note: 'Note:',
	appended: 'Attached files',
};

export const formatAddress = ({ name, address }: EmailAddress): string =>
	name && address && name !== address ? `${name} <${address}>` : (name ?? address ?? '');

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
	event: EmailCalendarEvent,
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
		if (start.floating && start.zone) text += ` (${start.zone})`;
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
export function describeNotices({ notices = [] }: EmailMessage): string {
	const objects = notices.filter((notice) => notice.kind === 'ole-object');
	const text = notices.flatMap(({ kind }) => (kind === 'ole-object' ? [] : [NOTICES[kind]]));
	if (objects.length)
		text.push(
			`Embedded objects are not shown: ${objects.map(({ name }) => name ?? 'unnamed').join('; ')}.`,
		);
	return text.join(' ');
}

export interface HeaderOptions {
	labels?: Partial<EmailPdfLabels>;
	locale?: string;
	timeZone?: string;
	includeBcc?: boolean;
}

/** The header block's label and value pairs, in order, empty fields left out. */
export function headerFields(message: EmailMessage, options: HeaderOptions): [string, string][] {
	const labels = { ...DEFAULT_LABELS, ...options.labels };
	const list = (addresses: readonly EmailAddress[]) => addresses.map(formatAddress).join('; ');
	const authors = message.authors ?? (message.from ? [message.from] : []);
	const fields: [string, string][] = [
		[labels.from, list(authors)],
		[labels.sent, message.date ? formatSent(message.date, options) : ''],
		[labels.to, list(message.to)],
		[labels.cc, list(message.cc)],
		[labels.bcc, options.includeBcc ? list(message.bcc) : ''],
		[labels.subject, message.subject],
		[labels.when, message.calendar ? formatWhen(message.calendar, options) : ''],
		[labels.location, message.calendar?.location ?? ''],
		[labels.repeats, message.calendar ? describeRepeats(message.calendar, options.locale) : ''],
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
		[
			labels.attachments,
			message.attachments
				.filter((attachment) => !attachment.inline)
				.map((attachment) => attachment.name)
				.join('; '),
		],
		[labels.note, describeNotices(message)],
	];
	return fields.filter(([, value]) => value);
}
