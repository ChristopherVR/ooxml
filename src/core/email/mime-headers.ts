// RFC 5322 header fields, RFC 2047 encoded words, RFC 2045 / 2231 parameters and address lists.
// Inputs are binary strings (one character per byte); outputs are decoded text.

import { binaryBytes, decodeText } from './charsets';
import type { EmailAddress } from './model';
import { decodeBase64Lenient, decodeQuotedPrintable } from './transfer';

export interface HeaderField {
	name: string;
	/** The unfolded value, decoded (UTF-8 when valid, else Windows-1252) but with encoded words kept. */
	raw: string;
}

/**
 * Split a part into its header section and body offset (after the blank line). Only
 * `source[from, to)` is searched, so a caller bounds the scan by passing a window.
 */
export function splitHeaders(source: string, from = 0, to = source.length) {
	const view = source.slice(from, to);
	if (view.startsWith('\r\n')) return { headerEnd: from, bodyStart: from + 2 };
	if (view.startsWith('\n')) return { headerEnd: from, bodyStart: from + 1 };
	const lf = view.indexOf('\n\n');
	const crlf = view.indexOf('\r\n\r\n');
	if (lf < 0 && crlf < 0) return { headerEnd: to, bodyStart: to };
	if (crlf >= 0 && (lf < 0 || crlf < lf))
		return { headerEnd: from + crlf, bodyStart: from + crlf + 4 };
	return { headerEnd: from + lf, bodyStart: from + lf + 2 };
}

/** C0 control characters other than tab, CR and LF, and DEL: never meaningful in a header. */
export const CONTROL_CHARACTERS = /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/g;

const headerText = (raw: string): string => decodeText(binaryBytes(raw), undefined);

/**
 * The header fields of a header section, unfolded, in order. A `binary` section (one character
 * per byte) is decoded as UTF-8 when valid and Windows-1252 otherwise; a text one is kept.
 */
export function parseHeaderFields(section: string, binary = true): HeaderField[] {
	const fields: HeaderField[] = [];
	for (const line of section.split(/\r?\n/)) {
		if (/^[ \t]/.test(line) && fields.length) {
			fields[fields.length - 1]!.raw += ` ${line.trim()}`;
			continue;
		}
		const colon = line.indexOf(':');
		if (colon <= 0) continue;
		fields.push({ name: line.slice(0, colon).trim(), raw: line.slice(colon + 1).trim() });
	}
	for (const field of fields) {
		if (binary) field.raw = headerText(field.raw);
		// Mail readers drop a stray control character from a field value rather than the message.
		field.raw = field.raw.replace(CONTROL_CHARACTERS, '');
	}
	return fields;
}

export function headerValue(fields: readonly HeaderField[], name: string): string | undefined {
	const lower = name.toLowerCase();
	return fields.find((field) => field.name.toLowerCase() === lower)?.raw;
}

const ENCODED_WORD = /=\?([^?\s]{1,64})\?([bBqQ])\?([^?\s]*)\?=/g;

/** Decode RFC 2047 encoded words; white space between two adjacent encoded words is dropped. */
export function decodeEncodedWords(value: string): string {
	if (!value.includes('=?')) return value;
	const joined = value.replace(/(\?=)\s+(?==\?)/g, '$1');
	return joined.replace(ENCODED_WORD, (whole, charset: string, kind: string, text: string) => {
		const bytes =
			kind.toUpperCase() === 'B'
				? decodeBase64Lenient(text)
				: decodeQuotedPrintable(text.replace(/_/g, ' '), false);
		// RFC 2231 allows a language suffix: `utf-8*en`.
		const label = charset.split('*')[0] ?? '';
		return bytes ? decodeText(bytes, label) : whole;
	});
}

/** Splits at `separator` outside quotes, angle brackets and comments. */
function splitOutside(value: string, separator: string): string[] {
	const out: string[] = [];
	let current = '';
	let quoted = false;
	let angle = 0;
	let comment = 0;
	for (let i = 0; i < value.length; i++) {
		const ch = value[i]!;
		if (ch === '\\' && (quoted || comment) && i + 1 < value.length) {
			current += ch + value[++i];
			continue;
		}
		if (ch === '"' && !comment) quoted = !quoted;
		else if (!quoted && ch === '(') comment++;
		else if (!quoted && ch === ')' && comment) comment--;
		else if (!quoted && !comment && ch === '<') angle++;
		else if (!quoted && !comment && ch === '>' && angle) angle--;
		else if (!quoted && !comment && !angle && ch === separator) {
			out.push(current);
			current = '';
			continue;
		}
		current += ch;
	}
	out.push(current);
	return out;
}

const unquote = (text: string): string => {
	const trimmed = text.trim();
	return trimmed.length >= 2 && trimmed.startsWith('"') && trimmed.endsWith('"')
		? trimmed.slice(1, -1).replace(/\\(.)/g, '$1')
		: trimmed;
};

export interface ContentType {
	/** `type/subtype`, lower case. */
	value: string;
	params: Map<string, string>;
}

/** A `Content-Type` or `Content-Disposition` value and its parameters (RFC 2231 included). */
export function parseParameterized(value: string | undefined): ContentType {
	const [head = '', ...rest] = splitOutside(value ?? '', ';');
	const params = new Map<string, string>();
	const pieces = new Map<string, { index: number; text: string; encoded: boolean }[]>();
	for (const item of rest) {
		const eq = item.indexOf('=');
		if (eq <= 0) continue;
		const key = item.slice(0, eq).trim().toLowerCase();
		const text = unquote(item.slice(eq + 1));
		const continued = /^(.+?)\*(\d{1,3})(\*?)$/.exec(key);
		if (continued) {
			const list = pieces.get(continued[1]!) ?? [];
			if (list.length < 100)
				list.push({ index: Number(continued[2]), text, encoded: !!continued[3] });
			pieces.set(continued[1]!, list);
		} else if (key.endsWith('*')) params.set(key.slice(0, -1), rfc2231(text, true));
		else params.set(key, decodeEncodedWords(text));
	}
	for (const [key, list] of pieces) {
		list.sort((a, b) => a.index - b.index);
		const first = list[0];
		if (!first?.encoded) {
			params.set(key, decodeEncodedWords(list.map((piece) => piece.text).join('')));
			continue;
		}
		// Only the first piece carries `charset'language'`; later encoded pieces are bare %XX.
		const [charset = '', , ...firstText] = first.text.split("'");
		const bytes = list
			.map((piece, index) =>
				piece.encoded ? percentDecode(index ? piece.text : firstText.join("'")) : piece.text,
			)
			.join('');
		params.set(key, decodeText(binaryBytes(bytes), charset || undefined));
	}
	return { value: head.trim().toLowerCase(), params };
}

const percentDecode = (text: string): string =>
	text.replace(/%([0-9a-f]{2})/gi, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)));

function rfc2231(text: string, encoded: boolean): string {
	if (!encoded) return text;
	const parts = text.split("'");
	if (parts.length < 3) return decodeText(binaryBytes(percentDecode(text)), undefined);
	const [charset = '', , ...value] = parts;
	return decodeText(binaryBytes(percentDecode(value.join("'"))), charset || undefined);
}

const stripComments = (text: string): string => {
	let out = '';
	let depth = 0;
	let quoted = false;
	for (const ch of text) {
		if (ch === '"' && !depth) quoted = !quoted;
		if (!quoted && ch === '(') depth++;
		else if (!quoted && ch === ')' && depth) depth--;
		else if (!depth) out += ch;
	}
	return out;
};

/** The mailboxes of an address list; groups (`team: a@x, b@y;`) are flattened. */
export function parseAddressList(value: string | undefined): EmailAddress[] {
	if (!value) return [];
	const out: EmailAddress[] = [];
	for (let item of splitOutside(value, ',')) {
		// A group's display name ends at its colon; its closing `;` ends the list.
		const colon = splitOutside(item, ':');
		if (colon.length > 1 && !/<[^>]*$/.test(colon[0]!)) item = colon.slice(1).join(':');
		item = item.replace(/;\s*$/, '');
		const address = parseMailbox(item);
		if (address) out.push(address);
	}
	return out;
}

function parseMailbox(text: string): EmailAddress | undefined {
	const angle = /<([^<>]*)>\s*$/.exec(text);
	if (angle) {
		const name = decodeEncodedWords(unquote(stripComments(text.slice(0, angle.index))));
		const address = angle[1]!.trim();
		return { ...(name && { name }), ...(address && { address }) };
	}
	const commented = /\(([^()]*)\)/.exec(text);
	const address = stripComments(text).trim();
	if (!address) return undefined;
	const name = commented ? decodeEncodedWords(commented[1]!.trim()) : '';
	if (!address.includes('@')) return { name: decodeEncodedWords(unquote(address)) };
	return { ...(name && { name }), address };
}

/** An RFC 5322 date (obsolete forms and a trailing zone comment included), or undefined. */
export function parseMailDate(value: string | undefined): Date | undefined {
	if (!value) return undefined;
	const text = stripComments(value).replace(/\s+/g, ' ').trim();
	const time = Date.parse(text.replace(/^[A-Za-z]{3},\s*/, ''));
	return Number.isFinite(time) ? new Date(time) : undefined;
}
