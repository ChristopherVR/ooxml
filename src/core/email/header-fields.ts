// The fields of Outlook's memo-style header block, shared by the PDF and HTML exports.

import type { EmailAddress, EmailMessage } from './model';
import type { EmailPdfLabels } from './pdf-export';

export const DEFAULT_LABELS: EmailPdfLabels = {
	from: 'From:',
	sent: 'Sent:',
	to: 'To:',
	cc: 'Cc:',
	bcc: 'Bcc:',
	subject: 'Subject:',
	attachments: 'Attachments:',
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
		[
			labels.attachments,
			message.attachments
				.filter((attachment) => !attachment.inline)
				.map((attachment) => attachment.name)
				.join('; '),
		],
	];
	return fields.filter(([, value]) => value);
}
