// `exportEmailHtml`: options, report and result types, and the entry that loads the sanitiser
// on first use. The document is for a caller that prints with a browser engine and still wants
// the header block and attachment list of `exportEmailPdf`.

import type { EmailPdfLabels } from './pdf-export';
import type { EmailAttachment, EmailMessage } from './model';
import { onDemand } from './on-demand';

export interface EmailHtmlExportOptions {
	/** A line above the header block, as Outlook prints the mailbox owner's name. */
	heading?: string;
	/** Header labels, for another language. */
	labels?: Partial<EmailPdfLabels>;
	/** The locale and time zone of the Sent date; the runtime's by default. */
	locale?: string;
	timeZone?: string;
	/** List Bcc recipients when the message has them; false by default. */
	includeBcc?: boolean;
	/** Total bytes of inlined picture URLs. May lower the 24 MiB limit; 0 omits all pictures. */
	maxInlinePictureBytes?: number;
}

export interface EmailHtmlExportResult {
	/** A complete UTF-8 HTML document that loads nothing: no scripts, no remote content. */
	html: string;
	report: {
		/** Which body was written. */
		body: 'html' | 'text' | 'none';
		/** What was left out, one entry per kind (`remote-picture`, `picture`, `picture-budget`, `not-interpreted`). */
		omitted: { kind: string; reason: string }[];
	};
	/** The listed attachments (every one but the pictures the document shows), for the caller to save or convert. */
	attachments: EmailAttachment[];
}

/**
 * A parsed message as one self-contained, sanitised HTML document: the header block, then the
 * body with `cid:` pictures inlined as `data:` URLs. Scripts, event handlers, forms, frames,
 * remote pictures and style sheet URLs are removed.
 */
export async function exportEmailHtml(
	message: EmailMessage,
	options: EmailHtmlExportOptions = {},
): Promise<EmailHtmlExportResult> {
	const { emailHtmlDocument } = await onDemand(import('./html-document'), 'The e-mail HTML writer');
	return emailHtmlDocument(message, options);
}
