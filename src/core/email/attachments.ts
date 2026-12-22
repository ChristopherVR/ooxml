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

/**
 * Mark the attachments the HTML body refers to by `cid:`. An export still lists one that it could
 * not draw or that the body hides.
 */
export function markInlineAttachments(message: EmailMessage): void {
	const html = message.body.html && withoutComments(message.body.html);
	if (!html) return;
	const referenced = new Set<string>();
	for (const match of html.matchAll(/cid:([^"'\s>)]{1,256})/gi))
		referenced.add(safeDecode(match[1]!).toLowerCase());
	for (const attachment of message.attachments)
		if (attachment.contentId && referenced.has(attachment.contentId.toLowerCase()))
			attachment.inline = true;
}

function withoutComments(html: string): string {
	let out = '';
	let at = 0;
	for (;;) {
		const start = html.indexOf('<!--', at);
		if (start < 0) return out + html.slice(at);
		out += html.slice(at, start);
		const end = html.indexOf('-->', start + 4);
		if (end < 0) return out;
		at = end + 3;
	}
}

function safeDecode(text: string): string {
	try {
		return decodeURIComponent(text);
	} catch {
		return text;
	}
}
