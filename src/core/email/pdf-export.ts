// `exportEmailPdf`: options, report and result types, and the entry that loads the renderer (and
// with it the PDF writer) on first use, so reading mail does not download the writer.

import type { PdfFontFile } from '../pdf/write/pdf-embedded-font';
import type { EmailAttachment, EmailMessage } from './model';
import { onDemand } from './on-demand';

export interface EmailPdfLabels {
	from: string;
	sent: string;
	to: string;
	cc: string;
	bcc: string;
	subject: string;
	attachments: string;
	/** What is signed, encrypted or not shown. */
	note: string;
	/** The heading over the list of files that `appendAttachments` adds. */
	appended: string;
	/** A meeting's time and place, repetition, organizer and attendees. */
	when: string;
	location: string;
	repeats: string;
	/** The single dates a series adds, changes or cancels. */
	changes: string;
	/** The further events of an invitation. */
	others: string;
	organizer: string;
	attendees: string;
}

/** Limits of `appendAttachments`, over the whole export: attached messages share them. */
export interface EmailAppendOptions {
	/** Most files tried; 20 by default. */
	maxFiles?: number;
	/** Largest file, in bytes; 25 MiB by default. */
	maxFileBytes?: number;
	/** All files together, in bytes; 100 MiB by default. */
	maxTotalBytes?: number;
	/** Most pages added; 500 by default. */
	maxPages?: number;
	/** How deep files attached to attached messages are followed; 3 by default. */
	maxDepth?: number;
	/**
	 * How long files are printed and copied for, in milliseconds; 60,000 by default. A file being
	 * printed when the time is up is finished; those after it are listed as left out.
	 */
	maxTime?: number;
}

/** What became of one attached file. */
export interface EmailAppendedFile {
	name: string;
	/** How many pages were added; 0 when the file was left out. */
	pages: number;
	/** Why it was left out. */
	reason?: string;
	/** What its printer left out of the pages. */
	notes?: string[];
}

export interface EmailPdfOptions {
	/** `a4` (default), `letter`, or a size in points. */
	pageSize?: 'a4' | 'letter' | { width: number; height: number };
	/** Page margin in points; 54 (three quarters of an inch) by default. */
	margin?: number;
	/** Body font size in points; 11 by default. */
	fontSize?: number;
	/** The text family; `Calibri` by default (a standard PDF font stands in unless `fonts` has it). */
	fontFamily?: string;
	/** The family of preformatted and code text; `Courier New` by default. */
	monospaceFamily?: string;
	/** Font files to embed. Needed for text outside Windows-1252 and for PDF/A. */
	fonts?: readonly PdfFontFile[];
	/** Write a PDF/A-2 file (B, or U when every font is embedded). */
	pdfA?: boolean;
	/** A line printed above the header block, as Outlook prints the mailbox owner's name. */
	heading?: string;
	/**
	 * Print the header block (the heading, the thick rule and the fields); true by default. False
	 * prints the body alone from the top of the first page, as a browser prints an HTML page.
	 */
	header?: boolean;
	/** Header labels, for another language. */
	labels?: Partial<EmailPdfLabels>;
	/** The locale and time zone of the Sent date; the runtime's by default. */
	locale?: string;
	timeZone?: string;
	/** Print Bcc recipients when the message has them; false by default, as Outlook does. */
	includeBcc?: boolean;
	/**
	 * Print background colours of the body, tables, cells and button-styled links; true by
	 * default. Either way, text whose colour would vanish on the page is printed black.
	 */
	backgrounds?: boolean;
	/**
	 * Add the attached files' pages after the message's: PDF, Word, Excel, PowerPoint, pictures and
	 * attached messages. A list of the files says how many pages each has, or why it is left out.
	 * False by default. The other areas' exports load only when a file needs them.
	 */
	appendAttachments?: boolean | EmailAppendOptions;
	/** Stop with a RangeError past this many pages of the message itself; 2000 by default. */
	maxPages?: number;
	/** The PDF creation date; now by default. */
	date?: Date;
}

export interface EmailPdfReport {
	/** All pages, those of appended files included. */
	pages: number;
	/** The attached files, with `appendAttachments`. */
	appended?: EmailAppendedFile[];
	/** Which body was printed. */
	body: 'html' | 'text' | 'none';
	embeddedFonts: string[];
	/** Standard PDF fonts written in place of the requested family. */
	substitutedFonts: string[];
	/** What was left out or drawn differently, one entry per kind. */
	omitted: { kind: string; reason: string }[];
	notes: string[];
	pdfA?: { part: 2; level: 'B' | 'U'; conformant: boolean };
}

export interface EmailPdfResult {
	bytes: Uint8Array;
	report: EmailPdfReport;
	/** The listed attachments (every one but the pictures the pages show), for the caller to save or convert. */
	attachments: EmailAttachment[];
}

/** Print a parsed message as a PDF: Outlook's header block, then the body. */
export async function exportEmailPdf(
	message: EmailMessage,
	options: EmailPdfOptions = {},
): Promise<EmailPdfResult> {
	const [writer, { renderEmailPdf }] = await onDemand(
		Promise.all([import('../pdf/write/index'), import('./pdf-render')]),
		'The e-mail printer',
	);
	return renderEmailPdf(writer, message, options);
}
