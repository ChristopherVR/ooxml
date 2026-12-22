// What an S/MIME part holds (RFC 8551): the content of opaque signed data, whose signature is not
// checked, or the fact that it is encrypted, which is never decrypted. The Cryptographic Message
// Syntax (RFC 5652) is read as BER, since senders that stream write indefinite lengths.

import type { EmailMessage, EmailNotice } from './model';

export type SmimeContent =
	| { kind: 'signed'; content: Uint8Array }
	| { kind: 'encrypted' }
	| { kind: 'unreadable' };

const SEQUENCE = 0x30;
const OCTETS = 0x04;
const CONSTRUCTED = 0x20;
const EXPLICIT = 0xa0;
const MAX_DEPTH = 16;
const MAX_VALUES = 1_000_000;

const CMS = '2a864886f70d0107';
const SMIME_CONTENT = '2a864886f70d01091001';
const SIGNED = `${CMS}02`;
/** Enveloped, encrypted and authenticated-enveloped data. */
const ENCRYPTED = new Set([`${CMS}03`, `${CMS}06`, `${SMIME_CONTENT}17`]);

class BerReader {
	at = 0;
	#values = 0;
	constructor(readonly bytes: Uint8Array) {}
	/** The tag and end of the value at the cursor, which moves to its content; no end if indefinite. */
	header(): { tag: number; end: number | undefined } {
		if (++this.#values > MAX_VALUES) throw new Error('Too many values.');
		const tag = this.#byte();
		if ((tag & 0x1f) === 0x1f) throw new Error('Unsupported tag.');
		const first = this.#byte();
		if (first === 0x80 && tag & CONSTRUCTED) return { tag, end: undefined };
		let length = first;
		if (first & 0x80) {
			if (first === 0x80 || first > 0x84) throw new Error('Unsupported length.');
			length = 0;
			for (let count = first & 0x7f; count; count--) length = length * 256 + this.#byte();
		}
		const end = this.at + length;
		if (end > this.bytes.length) throw new Error('Truncated.');
		return { tag, end };
	}
	#byte(): number {
		const byte = this.bytes[this.at++];
		if (byte === undefined) throw new Error('Truncated.');
		return byte;
	}
	/** Move into a value of the given tag. */
	enter(tag: number): number | undefined {
		const found = this.header();
		if (found.tag !== tag) throw new Error('Unexpected value.');
		return found.end;
	}
	/** Whether the content that ends at `end` (or at the end-of-contents mark) is over. */
	done(end: number | undefined): boolean {
		if (end !== undefined) return this.at >= end;
		if (this.bytes[this.at] !== 0 || this.bytes[this.at + 1] !== 0) return false;
		this.at += 2;
		return true;
	}
	skip(depth = 0): void {
		if (depth > MAX_DEPTH) throw new Error('Nested too deeply.');
		const { end } = this.header();
		if (end !== undefined) this.at = end;
		else while (!this.done(end)) this.skip(depth + 1);
	}
	oid(): string {
		const end = this.enter(0x06)!;
		if (end - this.at > 32) throw new Error('Unsupported type.');
		const id = this.bytes.subarray(this.at, end);
		this.at = end;
		return Array.from(id, (byte) => byte.toString(16).padStart(2, '0')).join('');
	}
	/** The pieces of an octet string, which streaming senders cut up. */
	octets(pieces: Uint8Array[], depth = 0): void {
		if (depth > MAX_DEPTH) throw new Error('Nested too deeply.');
		const { tag, end } = this.header();
		if ((tag & ~CONSTRUCTED) !== OCTETS) throw new Error('Unexpected value.');
		if (tag & CONSTRUCTED) while (!this.done(end)) this.octets(pieces, depth + 1);
		else {
			pieces.push(this.bytes.subarray(this.at, end));
			this.at = end!;
		}
	}
}

/** Read an `application/pkcs7-mime` body. Never throws. */
export function readSmime(bytes: Uint8Array): SmimeContent {
	try {
		const reader = new BerReader(bytes);
		reader.enter(SEQUENCE);
		const type = reader.oid();
		if (ENCRYPTED.has(type)) return { kind: 'encrypted' };
		if (type !== SIGNED) return { kind: 'unreadable' };
		reader.enter(EXPLICIT);
		reader.enter(SEQUENCE); // SignedData
		reader.skip(); // version
		reader.skip(); // digestAlgorithms
		reader.enter(SEQUENCE); // encapContentInfo
		reader.oid();
		reader.enter(EXPLICIT);
		const pieces: Uint8Array[] = [];
		reader.octets(pieces);
		const content = new Uint8Array(pieces.reduce((sum, piece) => sum + piece.length, 0));
		let at = 0;
		for (const piece of pieces) {
			content.set(piece, at);
			at += piece.length;
		}
		return { kind: 'signed', content };
	} catch {
		return { kind: 'unreadable' };
	}
}

/** Record a notice once per kind and name. */
export function addNotice(message: EmailMessage, kind: EmailNotice['kind'], name?: string): void {
	const notices = (message.notices ??= []);
	if (!notices.some((notice) => notice.kind === kind && notice.name === name))
		notices.push({ kind, ...(name && { name }) });
}
