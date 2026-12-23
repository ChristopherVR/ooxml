// The one message model `parseEml` (RFC 5322 / MIME) and `parseMsg` (Outlook, [MS-OXMSG]) both
// produce, and `exportEmailPdf` prints.

import type { EmailCalendarEvent } from './calendar';

export type { EmailOtherEvent, EmailSeriesDate } from './calendar-dates';
export type { EmailCalendarAttendee, EmailCalendarEvent, EmailCalendarTime } from './calendar';

/** A mailbox: a display name, an address, or both. */
export interface EmailAddress {
	name?: string;
	/** The SMTP address, or the Exchange (X.500) address when the message holds no SMTP one. */
	address?: string;
}

/** A file carried by the message. Inline pictures (`cid:`) are attachments with `contentId`. */
export interface EmailAttachment {
	/** The file name, `attachment-<n>` when the message gives none. */
	name: string;
	/** The MIME type, lower case; `application/octet-stream` when unknown. */
	mimeType: string;
	/** The decoded bytes. Empty for an Outlook embedded message (read `message` instead). */
	bytes: Uint8Array;
	/** The `Content-ID` without its angle brackets, for `cid:` references in the HTML body. */
	contentId?: string;
	/** The `Content-Location` the sender gave it (RFC 2557): a name to match, never to fetch. */
	contentLocation?: string;
	/** True when the body shows it in place (an inline picture) rather than as a listed file. */
	inline: boolean;
	/** An attached message (`message/rfc822`, or an Outlook embedded message), parsed. */
	message?: EmailMessage;
}

/** The body in the forms the message holds. `html` wins when printing. */
export interface EmailBody {
	text?: string;
	html?: string;
	/** Where `html` came from: a MIME or `PidTagHtml` part, or HTML encapsulated in RTF. */
	htmlSource?: 'html' | 'rtf';
	/** The `Content-Location` of the first HTML part, which relative addresses in it start from. */
	htmlLocation?: string;
	/** Where `text` came from, when it was converted from RTF. */
	textSource?: 'text' | 'rtf';
}

/** Something a reader of the printed message has to know about it. */
export interface EmailNotice {
	/**
	 * `signed`: a digital signature that was not checked. `encrypted`: content that was not decrypted.
	 * `unreadable`: signed or protected content that could not be read. `ole-object`: an embedded
	 * object, listed by `name` only.
	 */
	kind: 'signed' | 'encrypted' | 'unreadable' | 'ole-object';
	name?: string;
}

export interface EmailMessage {
	format: 'eml' | 'msg';
	subject: string;
	/** The (first) author. */
	from?: EmailAddress;
	/** Every author, when the From field lists more than one (RFC 5322 allows several). */
	authors?: EmailAddress[];
	to: EmailAddress[];
	cc: EmailAddress[];
	bcc: EmailAddress[];
	/** The sent (or, for an unsent draft, created) time. */
	date?: Date;
	/** Every top-level header field in order, names as written. `.msg` has them only when it was received. */
	headers: { name: string; value: string }[];
	body: EmailBody;
	/** The meeting of an invitation (`text/calendar`) or an Outlook appointment or meeting request. */
	calendar?: EmailCalendarEvent;
	attachments: EmailAttachment[];
	/** Content that is signed or that this package does not interpret, stated in the header block. */
	notices?: EmailNotice[];
	/** What could not be read exactly (an unknown charset, a malformed part, a corrupt RTF body). */
	warnings: string[];
}
