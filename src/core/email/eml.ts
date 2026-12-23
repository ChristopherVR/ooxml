// `parseEml`: an RFC 5322 message with MIME (RFC 2045-2047, 2231) to the shared message model.
// The message is read as a binary string, one character per byte, so offsets are byte offsets.

import { decodeText, latin1 } from './charsets';
import { EmailBudget, EmailFormatError, EmailLimitError, type EmailReadOptions } from './limits';
import {
	CONTROL_CHARACTERS,
	decodeEncodedWords,
	headerValue,
	parseAddressList,
	parseHeaderFields,
	parseMailDate,
	parseParameterized,
	splitHeaders,
	type HeaderField,
} from './mime-headers';
import type { EmailAttachment, EmailMessage } from './model';
import { attachmentName, markInlineAttachments } from './attachments';
import { parseCalendar } from './calendar';
import { addNotice, readSmime } from './smime';
import { decodeTransfer } from './transfer';

interface Context {
	source: string;
	budget: EmailBudget;
	message: EmailMessage;
	/** The body's pieces in order: one per text part, or per alternative group. */
	segments: Segment[];
}

/** A text part, or the versions of one content that a `multipart/alternative` offers. */
interface Segment {
	text?: string;
	html?: string;
}

/** Parse an `.eml` file (RFC 5322 / MIME). Throws `EmailLimitError` past a limit. */
export function parseEml(input: Uint8Array | ArrayBuffer, options: EmailReadOptions = {}) {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const budget = new EmailBudget(options.limits);
	budget.input(bytes.length);
	if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0)
		throw new EmailFormatError('This is an Outlook .msg file; read it with parseMsg.');
	let source = latin1(bytes);
	// A UTF-8 byte order mark, and the `From sender date` separator line of an mbox export,
	// precede the header. `From : x` is a header field, not a separator.
	if (source.startsWith('\xef\xbb\xbf')) source = source.slice(3);
	if (/^From [^\s:]\S* /.test(source))
		source = source.slice(source.indexOf('\n') + 1 || source.length);
	return parseMessage(source, budget, 0);
}

/**
 * Read the S/MIME content an Outlook message keeps in an attachment ([MS-OXOSMIME]), its only one
 * by the specification: a whole `multipart/signed` entity, or opaque signed or encrypted data. Its body and attachments join
 * `message`; a body found there replaces the one Outlook copied out of it.
 */
export function readSmimeEntity(
	message: EmailMessage,
	outlookClass: string,
	budget: EmailBudget,
	depth: number,
): void {
	const secure = /^IPM\..*\bSMIME\b/i.test(outlookClass);
	const files = [...message.attachments];
	const typed = files.filter(({ mimeType, name }) => smimeType(mimeType, name));
	const only = secure && files.length === 1 ? files[0] : undefined;
	const body = only ?? files.find(({ mimeType, name }) => smimeType(mimeType, name) === 'body');
	for (const file of typed)
		if (file !== body && readSmime(file.bytes).kind === 'encrypted')
			addNotice(message, 'encrypted');
	// The message says it is protected, but not by what: no attachment, or none of the right kind.
	if (!body) return secure ? addNotice(message, 'unreadable') : undefined;
	const { bytes } = body;
	// Beside an ordinary body, such a file is only an attachment, which does not replace the body.
	if (!secure && Object.keys(message.body).length) {
		const encrypted = readSmime(bytes).kind === 'encrypted';
		return addNotice(message, encrypted ? 'encrypted' : 'unreadable');
	}
	const context: Context = { source: '', budget, message, segments: [] };
	const entity = bytes[0] === 0x30 ? undefined : latin1(bytes);
	if (entity === undefined) walkSmime(context, bytes, depth, undefined);
	else if (/^content-type\s*:\s*multipart\/signed\b/im.test(entity.slice(0, 4096)))
		walkEntity(context, entity, depth, undefined);
	else return addNotice(message, 'unreadable');
	if (!context.segments.length) return;
	message.body = {};
	composeBody(message, context.segments);
}

/** Walk the MIME entity `source`, content that came decoded out of another part. */
function walkEntity(
	context: Context,
	source: string,
	depth: number,
	group: Segment | undefined,
): void {
	const { budget } = context;
	budget.depth(depth);
	budget.part();
	const split = splitWindow(source, 0, source.length, budget);
	const headers = parseHeaderFields(source.slice(0, split.headerEnd));
	// Content signed without a MIME header is plain text.
	const typed = headerValue(headers, 'content-type') !== undefined || !split.headerEnd;
	walkPart(
		{ ...context, source },
		typed ? headers : [],
		typed ? split.bodyStart : 0,
		source.length,
		depth,
		group,
	);
}

/**
 * Whether a part is S/MIME data: the message itself (`body`), under its own type or, as some
 * gateways send it, as `smime.p7m` of no particular type; or another `.p7m` file (`file`).
 */
function smimeType(mime: string, name: string): 'body' | 'file' | undefined {
	if (/^application\/(?:x-)?pkcs7-mime$/.test(mime)) return 'body';
	if (!/\.p7m$/i.test(name.slice(-8))) return undefined;
	return mime === 'application/octet-stream' && /^smime\.p7m$/i.test(name) ? 'body' : 'file';
}

/** Walk what opaque S/MIME data holds, or note why it is not shown. */
function walkSmime(
	context: Context,
	bytes: Uint8Array,
	depth: number,
	group: Segment | undefined,
): void {
	const smime = readSmime(bytes);
	addNotice(context.message, smime.kind);
	if (smime.kind !== 'signed') return;
	context.budget.decoded(smime.content.length);
	walkEntity(context, latin1(smime.content), depth + 1, group);
}

/** A header field line: a name of printable ASCII other than the colon, then a colon. */
const FIELD_LINE = /^[\x21-\x39\x3b-\x7e]{1,76}[ \t]*:/;

/**
 * Whether `section` reads as an RFC 5322 header: it starts with a field (white space before it is
 * tolerated) and nearly every line is a field or a folded continuation of one. A stray control
 * character in a field value does not disqualify it, as mail clients keep such a message; a
 * section where control characters are frequent is binary. A PDF, a picture, HTML, CSV or random
 * bytes do not pass.
 */
function isMailHeader(section: string): boolean {
	const controls = section.match(CONTROL_CHARACTERS)?.length ?? 0;
	if (controls > 8 && controls * 16 > section.length) return false;
	const lines = section.split(/\r?\n/);
	if (!FIELD_LINE.test(lines[0]!.replace(/^[ \t]+/, ''))) return false;
	let fields = 1;
	let other = 0;
	for (let index = 1; index < lines.length; index++) {
		const line = lines[index]!;
		if (/^[ \t]/.test(line)) continue;
		if (FIELD_LINE.test(line)) fields++;
		else other++;
	}
	return other * 4 <= fields;
}

function parseMessage(source: string, budget: EmailBudget, depth: number): EmailMessage {
	budget.depth(depth);
	budget.part();
	const { headerEnd, bodyStart } = splitWindow(source, 0, source.length, budget);
	const headers = parseHeaderFields(source.slice(0, headerEnd));
	if (!headers.length || !isMailHeader(source.slice(0, headerEnd)))
		throw new EmailFormatError('The file has no message header fields.');
	const message: EmailMessage = {
		format: 'eml',
		subject: decodeEncodedWords(headerValue(headers, 'subject') ?? ''),
		to: parseAddressList(headerValue(headers, 'to')),
		cc: parseAddressList(headerValue(headers, 'cc')),
		bcc: parseAddressList(headerValue(headers, 'bcc')),
		headers: headers.map(({ name, raw }) => ({ name, value: decodeEncodedWords(raw) })),
		body: {},
		attachments: [],
		warnings: [],
	};
	budget.recipients(message.to.length + message.cc.length + message.bcc.length);
	const authors = parseAddressList(headerValue(headers, 'from') ?? headerValue(headers, 'sender'));
	if (authors[0]) message.from = authors[0];
	if (authors.length > 1) message.authors = authors.slice(0, 64);
	const date = parseMailDate(headerValue(headers, 'date'));
	if (date) message.date = date;
	const context: Context = { source, budget, message, segments: [] };
	walkPart(context, headers, bodyStart, source.length, depth, undefined);
	composeBody(message, context.segments);
	markInlineAttachments(message);
	return message;
}

/**
 * The body from its pieces in order. The plain text joins every piece that has one; when any
 * piece is HTML, the HTML body joins every piece, a plain-text-only one written as preformatted
 * text, so an introduction or footer beside an HTML alternative is still printed.
 */
function composeBody(message: EmailMessage, segments: readonly Segment[]): void {
	const texts = segments.flatMap((segment) => (segment.text === undefined ? [] : [segment.text]));
	if (texts.length) Object.assign(message.body, { text: texts.join('\n\n'), textSource: 'text' });
	if (!segments.some((segment) => segment.html !== undefined)) return;
	const html = segments.map((segment) => segment.html ?? textAsHtml(segment.text ?? '')).join('\n');
	Object.assign(message.body, { html, htmlSource: 'html' });
}

const textAsHtml = (text: string) =>
	`<div style="white-space:pre-wrap">${text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')}</div>`;

/** Header section bounds, searched only within the header size limit. */
function splitWindow(source: string, from: number, to: number, budget: EmailBudget) {
	const window = Math.min(to, from + budget.limits.maxHeaderBytes + 4);
	const found = splitHeaders(source, from, window);
	if (found.headerEnd === window && window < to) budget.header(window - from);
	return found;
}

function walkPart(
	context: Context,
	headers: readonly HeaderField[],
	start: number,
	end: number,
	depth: number,
	group: Segment | undefined,
): void {
	const { message, budget, source } = context;
	budget.depth(depth);
	const type = parseParameterized(headerValue(headers, 'content-type') ?? 'text/plain');
	const mime = type.value || 'text/plain';
	if (mime === 'multipart/signed') addNotice(message, 'signed');
	else if (mime === 'multipart/encrypted') addNotice(message, 'encrypted');
	if (mime.startsWith('multipart/')) {
		const boundary = type.params.get('boundary');
		if (!boundary) {
			message.warnings.push(`A ${mime} part has no boundary; it was read as text.`);
		} else {
			// An alternative's versions replace each other within its own group only; parts of
			// any other multipart (a related HTML part inside an alternative too) join their group.
			const alternative: Segment | undefined = mime === 'multipart/alternative' ? {} : undefined;
			for (const part of splitMultipart(source, start, end, boundary, budget)) {
				const split = splitWindow(source, part.start, part.end, budget);
				const childHeaders = parseHeaderFields(source.slice(part.start, split.headerEnd));
				walkPart(context, childHeaders, split.bodyStart, part.end, depth + 1, alternative ?? group);
			}
			if (alternative && group) Object.assign(group, alternative);
			else if (alternative && (alternative.text !== undefined || alternative.html !== undefined))
				context.segments.push(alternative);
			return;
		}
	}
	const raw = source.slice(start, end);
	const bytes = decodeTransfer(raw, headerValue(headers, 'content-transfer-encoding'));
	budget.decoded(bytes.length);
	const disposition = parseParameterized(headerValue(headers, 'content-disposition'));
	const filename = disposition.params.get('filename') ?? type.params.get('name');
	const isAttachment = disposition.value === 'attachment' || filename !== undefined;
	const warn = (text: string) => message.warnings.push(text);
	if (!isAttachment && (mime === 'text/plain' || mime === 'text/html')) {
		const key = mime === 'text/html' ? 'html' : 'text';
		let text = decodeText(bytes, type.params.get('charset'), warn);
		if (key === 'text' && type.params.get('format')?.toLowerCase() === 'flowed')
			text = unflow(text, type.params.get('delsp')?.toLowerCase() === 'yes');
		const location = key === 'html' && locationOf(headers);
		if (location) message.body.htmlLocation ??= location;
		if (group) group[key] = text;
		else context.segments.push({ [key]: text });
		return;
	}
	budget.attachment();
	if (mime === 'text/calendar' && !message.calendar) {
		const event = parseCalendar(decodeText(bytes, type.params.get('charset'), warn));
		if (event) message.calendar = event;
	}
	const contentId = headerValue(headers, 'content-id')?.trim().replace(/^<|>$/g, '');
	const contentLocation = locationOf(headers);
	const attachment: EmailAttachment = {
		name: filename || attachmentName(message.attachments.length + 1, mime),
		mimeType: mime,
		bytes,
		...(contentId && { contentId }),
		...(contentLocation && { contentLocation }),
		inline: false,
	};
	if (mime === 'message/rfc822') {
		try {
			attachment.message = parseMessage(latin1(bytes), budget, depth + 1);
			if (!filename && attachment.message.subject)
				attachment.name = `${attachment.message.subject.slice(0, 120)}.eml`;
		} catch (error) {
			if (error instanceof EmailLimitError) throw error;
			warn(`An attached message could not be read: ${(error as Error).message}`);
		}
	}
	message.attachments.push(attachment);
	const smime = smimeType(mime, attachment.name);
	if (smime === 'body') walkSmime(context, bytes, depth, group);
	else if (smime && readSmime(bytes).kind === 'encrypted') addNotice(message, 'encrypted');
}

/** Longer than any address a browser saves; a longer one is not kept. */
const MAX_LOCATION = 2048;

/** A part's `Content-Location`; a long one is folded, and white space is no part of it (RFC 2557). */
function locationOf(headers: readonly HeaderField[]): string | undefined {
	const value = headerValue(headers, 'content-location');
	if (value === undefined || value.length > 2 * MAX_LOCATION) return undefined;
	const location = value.replace(/\s/g, '');
	return location && location.length <= MAX_LOCATION ? location : undefined;
}

/** The byte ranges of a multipart body's parts, between its boundary delimiter lines. */
function splitMultipart(
	source: string,
	start: number,
	end: number,
	boundary: string,
	budget: EmailBudget,
): { start: number; end: number }[] {
	const delimiter = `--${boundary}`;
	const parts: { start: number; end: number }[] = [];
	let partStart = -1;
	let position = start;
	for (;;) {
		const at = source.indexOf(delimiter, position);
		if (at < 0 || at >= end) break;
		position = at + delimiter.length;
		const after = source[position];
		const close = source.startsWith('--', position);
		const atLineStart = at === start || source[at - 1] === '\n';
		if (!atLineStart || (!close && after !== undefined && !/[ \t\r\n]/.test(after))) continue;
		if (partStart >= 0) {
			let stop = at;
			if (source[stop - 1] === '\n') stop--;
			if (source[stop - 1] === '\r') stop--;
			parts.push({ start: partStart, end: Math.max(partStart, stop) });
		}
		if (close) return parts;
		budget.part();
		const lineEnd = source.indexOf('\n', position);
		partStart = lineEnd < 0 || lineEnd >= end ? end : lineEnd + 1;
		position = partStart;
	}
	if (partStart >= 0 && partStart < end) parts.push({ start: partStart, end });
	return parts;
}

/** RFC 3676 `format=flowed`: a line ending in a space continues on the next line. */
function unflow(text: string, delsp: boolean): string {
	const lines = text.split(/\r?\n/);
	let out = '';
	for (const line of lines) {
		const unstuffed = line.startsWith(' ') ? line.slice(1) : line;
		if (unstuffed.endsWith(' ') && unstuffed !== '-- ')
			out += delsp ? unstuffed.slice(0, -1) : unstuffed;
		else out += `${unstuffed}\n`;
	}
	return out.replace(/\n$/, '');
}
