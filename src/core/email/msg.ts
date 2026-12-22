// `parseMsg`: an Outlook message file ([MS-OXMSG], a compound file read by ole2's CFB reader,
// inlined at build time) to the shared message model.

import { parseOle2 } from '@christophervr/ole2/ole2-parser-read';
import type { Ole2File } from '@christophervr/ole2/ole2-parser-types';
import { markInlineAttachments, mimeTypeOf } from './attachments';
import { codePageLabel, decodeText } from './charsets';
import { EmailBudget, EmailFormatError, EmailLimitError, type EmailReadOptions } from './limits';
import {
	decodeEncodedWords,
	headerValue,
	parseAddressList,
	parseHeaderFields,
	parseMailDate,
	splitHeaders,
} from './mime-headers';
import type { EmailAddress, EmailAttachment, EmailMessage } from './model';
import {
	msgAttendee,
	msgCalendar,
	msgNames,
	type MsgNames,
	type MsgRecipient,
} from './msg-calendar';
import { indexStorages, MsgProperties, type StorageIndex } from './msg-properties';
import { decompressRtf } from './rtf-compressed';
import { readRtfBody, type RtfPlacedFile } from './rtf-body';
import { readSmimeEntity } from './eml';
import { addNotice } from './smime';

const TOP_LEVEL_HEADER = 32;
const EMBEDDED_HEADER = 24;
const CHILD_HEADER = 8;
const EMBEDDED_MESSAGE = '__SUBSTG1.0_3701000D';

interface Reader {
	file: Ole2File;
	index: StorageIndex;
	budget: EmailBudget;
	/** The file's named properties, which attached messages share. */
	names: MsgNames;
}

/** Parse an Outlook `.msg` file. Throws `EmailLimitError` past a limit. */
export function parseMsg(input: Uint8Array | ArrayBuffer, options: EmailReadOptions = {}) {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const budget = new EmailBudget(options.limits);
	budget.input(bytes.length);
	if (!(bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0))
		throw new EmailFormatError('This is not an Outlook .msg file (no compound file header).');
	let file: Ole2File;
	try {
		file = parseOle2(bytes);
	} catch (error) {
		throw new EmailFormatError(`The compound file cannot be read: ${(error as Error).message}`);
	}
	// Storages (recipients, attachments, embedded messages) are the parts; streams are their fields.
	budget.parts(file.entries.filter((entry) => entry.type !== 2).length);
	const index = indexStorages(file);
	const names = msgNames(new MsgProperties(file, ['__nameid_version1.0'], 0, index));
	const reader: Reader = { file, index, budget, names };
	const root = new MsgProperties(file, [], TOP_LEVEL_HEADER, reader.index);
	if (!root.has('__properties_version1.0'))
		throw new EmailFormatError('The compound file is not an Outlook message.');
	return readMessage(reader, root, 0);
}

function readMessage(reader: Reader, props: MsgProperties, depth: number): EmailMessage {
	const { budget } = reader;
	budget.depth(depth);
	props.codePage = props.int(0x3ffd) ?? props.int(0x3fde);
	const transport = props.string(0x007d);
	const headers = transport
		? parseHeaderFields(transport.slice(0, splitHeaders(transport).headerEnd), false)
		: [];
	const message: EmailMessage = {
		format: 'msg',
		subject: props.string(0x0037) ?? `${props.string(0x003d) ?? ''}${props.string(0x0e1d) ?? ''}`,
		to: [],
		cc: [],
		bcc: [],
		headers: headers.map(({ name, raw }) => ({ name, value: decodeEncodedWords(raw) })),
		body: {},
		attachments: [],
		warnings: [],
	};
	const from = sender(props, headerValue(headers, 'from'));
	if (from) message.from = from;
	const recipients = readRecipients(reader, props, message);
	const date =
		props.time(0x0039) ??
		props.time(0x0e06) ??
		parseMailDate(headerValue(headers, 'date')) ??
		props.time(0x3007);
	if (date) message.date = date;
	const calendar = msgCalendar(props, reader.names, message, recipients);
	if (calendar) message.calendar = calendar;
	const placed = readAttachments(reader, props, message, depth);
	readBody(reader, props, message, placed);
	const [signed, another] = message.attachments;
	if (signed && !another && /^IPM\..*\bSMIME\b/i.test(props.string(0x001a) ?? ''))
		readSmimeEntity(signed.bytes, message, budget, depth + 1);
	markInlineAttachments(message);
	return message;
}

function sender(props: MsgProperties, header: string | undefined): EmailAddress | undefined {
	const name = props.string(0x0042) ?? props.string(0x0c1a);
	const smtp = (props.string(0x5d02) ?? props.string(0x5d01))?.trim();
	const type = (props.string(0x0064) ?? props.string(0x0c1e))?.toUpperCase();
	const raw = props.string(0x0065) ?? props.string(0x0c1f);
	const fromHeader = parseAddressList(header)[0];
	const address = smtp || (type === 'EX' ? fromHeader?.address : undefined) || raw;
	if (!name && !address) return fromHeader;
	return { ...(name && { name }), ...(address && { address }) };
}

function readRecipients(
	reader: Reader,
	props: MsgProperties,
	message: EmailMessage,
): MsgRecipient[] {
	const recipients: MsgRecipient[] = [];
	const storages = props.storages('__RECIP_VERSION1.0_#');
	reader.budget.recipients(storages.length);
	for (const storage of storages) {
		const recipient = new MsgProperties(
			reader.file,
			[...props.path, storage.name],
			CHILD_HEADER,
			reader.index,
		);
		recipient.codePage = props.codePage;
		const name = recipient.string(0x3001);
		const address = (recipient.string(0x39fe) ?? recipient.string(0x3003))?.trim();
		const entry = { ...(name && { name }), ...(address && { address }) };
		const kind = (recipient.int(0x0c15) ?? 1) & 0x0f;
		(kind === 3 ? message.bcc : kind === 2 ? message.cc : message.to).push(entry);
		recipients.push({ ...entry, ...msgAttendee(recipient, kind) });
	}
	if (storages.length) return recipients;
	// No recipient table: the display lists are all there is.
	const names = (id: number) =>
		(props.string(id) ?? '')
			.split(';')
			.map((name) => name.trim())
			.filter(Boolean)
			.map((name) => ({ name }));
	message.to = names(0x0e04);
	message.cc = names(0x0e03);
	message.bcc = names(0x0e02);
	reader.budget.recipients(message.to.length + message.cc.length + message.bcc.length);
	return recipients;
}

function readBody(
	reader: Reader,
	props: MsgProperties,
	message: EmailMessage,
	placed: readonly EmailAttachment[],
): void {
	const { budget } = reader;
	const text = props.string(0x1000);
	if (text !== undefined) {
		budget.decoded(text.length * 2);
		message.body.text = text;
		message.body.textSource = 'text';
	}
	const htmlBytes = props.binary(0x1013);
	const html = htmlBytes
		? decodeText(htmlBytes, codePageLabel(props.int(0x3fde) ?? props.codePage ?? 65001))
		: props.string(0x1013);
	if (html !== undefined) {
		budget.decoded(html.length * 2);
		message.body.html = html;
		message.body.htmlSource = 'html';
		return;
	}
	const compressed = props.binary(0x1009);
	if (!compressed) return;
	try {
		const rtf = decompressRtf(compressed, budget);
		if (rtf.warning) message.warnings.push(rtf.warning);
		const body = readRtfBody(rtf.bytes, placed.map(placedFile));
		if (body.omitted) message.warnings.push(...body.omitted);
		if (body.html !== undefined) {
			message.body.html = body.html;
			message.body.htmlSource = 'rtf';
		}
		if (body.text !== undefined && message.body.text === undefined) {
			message.body.text = body.text;
			message.body.textSource = 'rtf';
		}
	} catch (error) {
		if (error instanceof EmailLimitError) throw error;
		message.warnings.push(`The RTF body could not be read: ${(error as Error).message}`);
	}
}

/** What stands in RTF text where each file is attached: a picture itself, any other file's name. */
const placedFile =
	(attachment: EmailAttachment): RtfPlacedFile =>
	(pictures) => {
		const name = attachment.name.replace(/[&<>"]/g, (char) => `&#${char.charCodeAt(0)};`);
		const image = pictures.image(attachment.bytes, name);
		if (image) attachment.inline = true;
		return image ?? `<i>[${name}]</i>`;
	};

/** Read the attached files; returns those placed within an RTF body, in the order of its text. */
function readAttachments(
	reader: Reader,
	props: MsgProperties,
	message: EmailMessage,
	depth: number,
): EmailAttachment[] {
	const { budget, file, index } = reader;
	const placed: { position: number; attachment: EmailAttachment }[] = [];
	for (const storage of props.storages('__ATTACH_VERSION1.0_#')) {
		budget.attachment();
		const path = [...props.path, storage.name];
		const attach = new MsgProperties(file, path, CHILD_HEADER, index);
		attach.codePage = props.codePage;
		const method = attach.int(0x3705) ?? 1;
		const name =
			attach.string(0x3707) ??
			attach.string(0x3704) ??
			attach.string(0x3001) ??
			`attachment-${message.attachments.length + 1}`;
		const contentId = attach.string(0x3712)?.trim().replace(/^<|>$/g, '');
		const bytes = attach.binary(0x3701) ?? new Uint8Array();
		budget.decoded(bytes.length);
		const attachment: EmailAttachment = {
			name,
			mimeType: attach.string(0x370e)?.toLowerCase() ?? mimeTypeOf(name),
			bytes,
			...(contentId && { contentId }),
			inline: false,
		};
		if (method === 5 && attach.has(EMBEDDED_MESSAGE)) {
			const embedded = new MsgProperties(file, [...path, EMBEDDED_MESSAGE], EMBEDDED_HEADER, index);
			attachment.message = readMessage(reader, embedded, depth + 1);
			attachment.mimeType = 'application/vnd.ms-outlook';
			if (!/\.msg$/i.test(attachment.name)) attachment.name = `${attachment.name}.msg`;
		} else if (method === 6) {
			message.warnings.push(`The OLE object attachment "${name}" is listed but not extracted.`);
			addNotice(message, 'ole-object', name);
		}
		message.attachments.push(attachment);
		// PidTagRenderingPosition; hidden files (PidTagAttachmentHidden) have no place in the text.
		const position = attach.int(0x370b) ?? -1;
		if (position !== -1 && !((attach.int(0x7ffe) ?? 0) & 0xffff))
			placed.push({ position: position >>> 0, attachment });
	}
	return placed.sort((a, b) => a.position - b.position).map(({ attachment }) => attachment);
}
