// Content-Transfer-Encoding decoders (RFC 2045): quoted-printable and base64. Inputs are binary
// strings; both decoders are linear and never produce more bytes than they read.

import { decodeBase64 } from '../digest/base64';
import { binaryBytes } from './charsets';

const HEX = /^[0-9A-Fa-f]{2}$/;

/** Quoted-printable to bytes. `body` honours soft line breaks (`=` at a line end). */
export function decodeQuotedPrintable(text: string, body = true): Uint8Array {
	const out = new Uint8Array(text.length);
	let length = 0;
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		if (code !== 0x3d) {
			out[length++] = code & 0xff;
			continue;
		}
		const pair = text.slice(i + 1, i + 3);
		if (HEX.test(pair)) {
			out[length++] = parseInt(pair, 16);
			i += 2;
			continue;
		}
		if (body) {
			// A soft line break, with any transport padding before it.
			const soft = /^[ \t]*\r?\n/.exec(text.slice(i + 1, i + 260));
			if (soft) {
				i += soft[0].length;
				continue;
			}
		}
		// A lone `=` is kept, as RFC 2045 recommends for robustness.
		out[length++] = code;
	}
	return out.slice(0, length);
}

/** Base64 to bytes, skipping characters outside the alphabet and stopping at padding. */
export function decodeBase64Lenient(text: string): Uint8Array | undefined {
	let clean = text.replace(/[^A-Za-z0-9+/=]/g, '');
	const pad = clean.indexOf('=');
	if (pad >= 0) clean = clean.slice(0, pad);
	if (clean.length % 4 === 1) clean = clean.slice(0, -1);
	return decodeBase64(clean);
}

/** Decode a part body by its transfer encoding; 7bit, 8bit, binary and unknown pass through. */
export function decodeTransfer(text: string, encoding: string | undefined): Uint8Array {
	const kind = encoding?.trim().toLowerCase();
	if (kind === 'base64') return decodeBase64Lenient(text) ?? new Uint8Array();
	if (kind === 'quoted-printable') return decodeQuotedPrintable(text);
	return binaryBytes(text);
}
