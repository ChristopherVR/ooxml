// Turns a message's attached files into PDF pages for `appendAttachments`: PDF files as they are,
// pictures one to a page, attached messages through this package's printer, and Word, Excel and
// PowerPoint files through theirs. Files are untrusted, so their number, size, pages and nesting
// are limited for the whole export, and a file that fails is named with the reason, never skipped
// silently. Nothing is fetched.

import type { PdfDocument, PdfLimits } from '../pdf/document';
import { mergePdfs, openForMerge } from '../pdf/merge';
import { PdfTimeError } from '../pdf/xref';
import { officeExport } from './append-office';
import { parseEmail } from './detect';
import { shownName } from './header-fields';
import type { EmailAttachment } from './model';
import { OfficeSizeError, OfficeTimeError } from './office-size';
import { EmailLoadError } from './on-demand';
import type { EmailAppendedFile, EmailPdfOptions } from './pdf-export';
import type { PdfWriter } from './pdf-flow';
import { picturePage } from './picture-page';

/** What the whole export, attached messages included, may still append. */
export class AppendBudget {
	files: number;
	bytes: number;
	pages: number;
	/** Bytes the appended pages may still take, however small the files were. */
	output = 256 * 1024 * 1024;
	/** When (as `Date.now()` counts) no more files are printed or copied. */
	readonly deadline: number;
	readonly maxFileBytes: number;
	readonly maxDepth: number;
	constructor(append: EmailPdfOptions['appendAttachments']) {
		const own = typeof append === 'object' ? append : {};
		const limit = (value: number | undefined, fallback: number) =>
			value !== undefined && value >= 0 ? value : fallback;
		this.files = limit(own.maxFiles, 20);
		this.bytes = limit(own.maxTotalBytes, 100 * 1024 * 1024);
		this.pages = limit(own.maxPages, 500);
		this.maxFileBytes = limit(own.maxFileBytes, 25 * 1024 * 1024);
		this.maxDepth = limit(own.maxDepth, 3);
		this.deadline = Date.now() + limit(own.maxTime, 60_000);
	}
}

/** The longest one PDF file may be read and copied for, in milliseconds. */
const MAX_FILE_TIME = 10_000;
const PDF_LIMITS: PdfLimits = {
	maxStreamBytes: 32 * 1024 * 1024,
	maxObjectBytes: 128 * 1024 * 1024,
};

export interface AppendContext {
	readonly name: string;
	readonly writer: PdfWriter;
	readonly options: EmailPdfOptions;
	readonly pagesLeft: number;
	/** When (as `Date.now()` counts) no more files are printed. */
	readonly deadline: number;
}

/** A file printed by one of the exports. */
export interface AppendedPdf {
	bytes: Uint8Array;
	report?: { omitted?: readonly { reason: string }[]; pdfA?: { conformant: boolean } };
}

/** Prints an attached message with what is left of the budget. */
export type PrintMessage = (
	message: NonNullable<EmailAttachment['message']>,
) => Promise<AppendedPdf>;

export interface AppendedFiles {
	files: EmailAppendedFile[];
	parts: { document: PdfDocument; title: string }[];
}

/** A reason to leave a file out, in words for the page. */
class LeftOut extends Error {}

const startsWith = (bytes: Uint8Array, text: string) =>
	[...text].every((char, index) => bytes[index] === char.charCodeAt(0));

const extensionOf = (name: string) => /\.([a-z0-9]{1,8})\s*$/i.exec(name)?.[1]?.toLowerCase() ?? '';

/** Types whose file name says nothing. */
const TYPES: readonly [RegExp, string][] = [
	[/wordprocessingml\.document$/, 'docx'],
	[/spreadsheetml\.sheet$/, 'xlsx'],
	[/presentationml\.presentation$/, 'pptx'],
	[/^application\/msword$/, 'doc'],
	[/^application\/vnd\.ms-excel$/, 'xls'],
	[/^application\/vnd\.ms-powerpoint$/, 'ppt'],
	[/^(?:application|text)\/rtf$/, 'rtf'],
	[/^text\/csv$/, 'csv'],
	[/^message\/rfc822$/, 'eml'],
	[/^application\/vnd\.ms-outlook$/, 'msg'],
];

async function print(
	attachment: EmailAttachment,
	context: AppendContext,
	printMessage: PrintMessage,
): Promise<AppendedPdf> {
	const { bytes, mimeType, name } = attachment;
	if (attachment.message) return printMessage(attachment.message);
	const { options, writer } = context;
	if (startsWith(bytes, '%PDF-') || extensionOf(name) === 'pdf' || mimeType === 'application/pdf') {
		if (options.pdfA) throw new LeftOut('a PDF file is not added to a PDF/A file');
		return { bytes };
	}
	const picture = await picturePage(writer, bytes, options);
	if (picture) return { bytes: picture };
	const known = extensionOf(name);
	const office = officeExport(known);
	const extension =
		office || known === 'eml' || known === 'msg'
			? known
			: (TYPES.find(([type]) => type.test(mimeType))?.[1] ?? '');
	if (extension === 'eml' || extension === 'msg') return printMessage(parseEmail(bytes));
	// A picture that `picturePage` could not read.
	if (
		/^image\/(?:png|jpeg|gif|bmp|tiff?)$/.test(mimeType) ||
		/^(?:png|jpe?g|gif|bmp|tiff?)$/.test(known)
	)
		throw new Error('The picture is damaged.');
	const run = office ?? officeExport(extension);
	if (!run) throw new LeftOut('this kind of file is not printed');
	return run(bytes, context);
}

function reasonOf(error: unknown): string {
	if (error instanceof LeftOut) return error.message;
	if (error instanceof EmailLoadError)
		return 'the part of the program that prints it could not be loaded';
	if (error instanceof OfficeSizeError) return 'the file holds too much to print';
	if (error instanceof OfficeTimeError) return 'printing the file took too long';
	if (error instanceof Error && /\bmax(?:Pages|Slides)\b/.test(error.message))
		return 'the attached files have too many pages';
	if (error instanceof PdfTimeError) return 'reading the file took too long';
	const code = (error as { code?: unknown } | null)?.code;
	if (code === 'password-required' || (error instanceof Error && /protected/.test(error.message)))
		return 'the file is protected';
	return 'the file is damaged, too large or could not be printed';
}

const reopen = (bytes: Uint8Array) =>
	openForMerge(bytes, { maxFileBytes: Infinity, maxPages: Infinity });

/** Print each listed attachment, within the budget. A file that cannot be added is given a reason. */
export async function appendFiles(
	attachments: readonly EmailAttachment[],
	budget: AppendBudget,
	options: EmailPdfOptions,
	writer: PdfWriter,
	printMessage: PrintMessage | undefined,
): Promise<AppendedFiles> {
	const files: EmailAppendedFile[] = [];
	const parts: AppendedFiles['parts'] = [];
	for (const attachment of attachments) {
		const { name, bytes } = attachment;
		try {
			if (budget.files < 1) throw new LeftOut('too many files are attached');
			if (Date.now() >= budget.deadline)
				throw new LeftOut('printing the attached files took too long');
			if (budget.pages < 1) throw new LeftOut('the attached files have too many pages');
			if (bytes.length > budget.maxFileBytes || bytes.length > budget.bytes)
				throw new LeftOut('the file is too large');
			budget.files--;
			budget.bytes -= bytes.length;
			const nest: PrintMessage = (message) => {
				if (!printMessage) throw new LeftOut('messages are attached within messages too deeply');
				return printMessage(message);
			};
			const { pages: before, output } = budget;
			const context = { name, writer, options, pagesLeft: before, deadline: budget.deadline };
			const printed = await print(attachment, context, nest);
			if (options.pdfA && printed.report?.pdfA && !printed.report.pdfA.conformant)
				throw new LeftOut('it could not be written as PDF/A');
			const deadline = Math.min(budget.deadline, Date.now() + MAX_FILE_TIME);
			const document = await openForMerge(printed.bytes, {
				...PDF_LIMITS,
				maxPages: before + 1,
				deadline,
			});
			if (document.pages.length > before)
				throw new LeftOut('the attached files have too many pages');
			// Copied once on its own, so a file that cannot be copied does not lose the others.
			const title = shownName(name);
			const limits = { maxBytes: output, deadline };
			const own = await mergePdfs([{ document, title, limits }]);
			if (own.bytes.length > output) throw new LeftOut('the file is too large');
			parts.push({ title, document: await reopen(own.bytes) });
			// Both count the files an attached message appended to itself, too.
			budget.pages = before - document.pages.length;
			budget.output = output - own.bytes.length;
			const notes = (printed.report?.omitted ?? []).map(({ reason }) => reason);
			if (own.undrawn)
				notes.push(
					'Notes or form fields that the file does not say how to draw, or links with very long addresses, are left out.',
				);
			if (document.missingPages)
				notes.push(
					`The file is damaged: ${document.missingPages} of the pages it lists are missing or listed twice.`,
				);
			files.push({ name, pages: document.pages.length, ...(notes.length && { notes }) });
		} catch (error) {
			files.push({ name, pages: 0, reason: reasonOf(error) });
		}
	}
	return { files, parts };
}
