import type { EmailMessage } from './model';

const EXTENSIONS: Readonly<Record<string, string>> = {
	'application/pdf': 'pdf',
	'image/png': 'png',
	'image/jpeg': 'jpg',
	'image/gif': 'gif',
	'text/plain': 'txt',
	'text/html': 'html',
	'text/calendar': 'ics',
	'message/rfc822': 'eml',
};

/** A name for an attachment its message does not name. */
export function attachmentName(index: number, mimeType: string): string {
	const extension = EXTENSIONS[mimeType] ?? 'bin';
	return `attachment-${index}.${extension}`;
}

/** The MIME type a file name suggests, for `.msg` attachments without `PidTagAttachMimeTag`. */
export function mimeTypeOf(name: string): string {
	const extension = /\.([a-z0-9]{1,8})$/i.exec(name)?.[1]?.toLowerCase();
	if (extension === 'jpeg') return 'image/jpeg';
	const found = Object.entries(EXTENSIONS).find(([, value]) => value === extension)?.[0];
	return found ?? 'application/octet-stream';
}

/** An attachment the HTML body refers to by `cid:` is shown in place, not listed. */
export function markInlineAttachments(message: EmailMessage): void {
	const html = message.body.html;
	if (!html) return;
	const referenced = new Set<string>();
	for (const match of html.matchAll(/cid:([^"'\s>)]{1,256})/gi))
		referenced.add(safeDecode(match[1]!).toLowerCase());
	for (const attachment of message.attachments)
		if (attachment.contentId && referenced.has(attachment.contentId.toLowerCase()))
			attachment.inline = true;
}

function safeDecode(text: string): string {
	try {
		return decodeURIComponent(text);
	} catch {
		return text;
	}
}
