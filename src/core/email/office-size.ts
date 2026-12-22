// How much an attached Office file asks for, counted before a reader builds anything from it: a few
// kilobytes of ZIP can hold millions of empty paragraphs. The markup of every part is scanned as it
// inflates, whatever the parts are called, and the scan stops at the first limit passed.

import { openZip, streamEntryGuarded, type ZipLimits } from '../opc/zip-limits';

export interface OfficeSizeLimits {
	/** Inflated bytes and parts of a package. */
	readonly zip: ZipLimits;
	/** Elements (or RTF control words) of all parts together. */
	readonly elements: number;
	/** Of those, the ones that cost the most: paragraphs, cells, shapes. */
	readonly items: number;
	/** The local names of `items`. */
	readonly names: ReadonlySet<string>;
	/** Characters between the tags; of an RTF file, those that are no digits of a picture. */
	readonly characters: number;
	/** Bytes of an old binary file, whose records this scan does not read; none by default. */
	readonly binary?: number;
	/** Count the fields of a text table, too. */
	readonly text?: boolean;
}

/** The file holds more than the exporter is willing to lay out. */
export class OfficeSizeError extends Error {}

function tooMuch(): never {
	throw new OfficeSizeError('The file holds too much to print.');
}

const LESS = 0x3c;
const MORE = 0x3e;
const COLON = 0x3a;
const NAME_LENGTH = 32;

/** `0` to `9`, `a` to `f`, `A` to `F` and white space. */
const isHex = (byte: number) =>
	byte <= 0x20 ||
	(byte >= 0x30 && byte <= 0x39) ||
	((byte | 0x20) >= 0x61 && (byte | 0x20) <= 0x66);

class Counter {
	#elements = 0;
	#items = 0;
	#characters = 0;
	/** Inside a tag, a comment or a declaration. */
	#tag = false;
	/** The name being read after a `<`; `undefined` outside one. */
	#name: string | undefined;
	constructor(readonly limits: OfficeSizeLimits) {}
	#count(item: boolean): void {
		if (++this.#elements > this.limits.elements || (item && ++this.#items > this.limits.items))
			tooMuch();
	}
	characters(count: number): void {
		if ((this.#characters += count) > this.limits.characters) tooMuch();
	}
	/** Count the start tags in a piece of XML. Zero bytes are skipped, so UTF-16 reads the same. */
	xml(bytes: Uint8Array): void {
		const { names } = this.limits;
		let text = 0;
		for (const byte of bytes) {
			if (byte === LESS) {
				this.#name = '';
				this.#tag = true;
			} else if (!this.#tag) {
				if (byte) text++;
			} else if (this.#name === undefined || !byte) {
				if (byte === MORE) this.#tag = false;
			} else if (byte === COLON) this.#name = '';
			else if (byte > 0x3f || (byte >= 0x2d && byte <= 0x39 && byte !== 0x2f)) {
				if (this.#name.length < NAME_LENGTH) this.#name += String.fromCharCode(byte);
			} else {
				if (this.#name) this.#count(names.has(this.#name));
				this.#name = undefined;
				if (byte === MORE) this.#tag = false;
			}
		}
		this.characters(text);
	}
	end(): void {
		this.#name = undefined;
		this.#tag = false;
	}
	/** Count RTF control words, groups and text. */
	rtf(bytes: Uint8Array): void {
		let text = 0;
		for (let at = 0; at < bytes.length; at++) {
			if (!isHex(bytes[at]!)) text++;
			if (bytes[at] === 0x7b) this.#count(false);
			if (bytes[at] !== 0x5c) continue;
			let word = '';
			while (word.length < 12 && bytes[at + 1]! >= 0x61 && bytes[at + 1]! <= 0x7a)
				word += String.fromCharCode(bytes[++at]!);
			this.#count(/^(?:par|sect|page|column|line|cell|row|nestcell|nestrow)$/.test(word));
			if (!word) at++;
		}
		this.characters(text);
	}
	/** Count the fields of a text table. */
	fields(bytes: Uint8Array): void {
		for (const byte of bytes)
			if (byte === 0x0a || byte === 0x2c || byte === 0x3b || byte === 0x09) this.#count(true);
	}
}

/** Throws an `OfficeSizeError` when `bytes` hold more than `limits` allow. */
export async function checkOfficeSize(bytes: Uint8Array, limits: OfficeSizeLimits): Promise<void> {
	const counter = new Counter(limits);
	if (bytes[0] === 0xd0 && bytes[1] === 0xcf) {
		if (bytes.length > (limits.binary ?? Infinity)) tooMuch();
		return;
	}
	if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
		if (startsLikeXml(bytes)) counter.xml(bytes);
		else counter.rtf(bytes);
		if (limits.text) counter.fields(bytes);
		return;
	}
	const zip = await openZip(bytes, limits.zip);
	let read = 0;
	for (const entry of Object.values(zip.files)) {
		if (entry.dir) continue;
		let first = true;
		for await (const chunk of streamEntryGuarded(entry, read, limits.zip)) {
			// Only XML starts with a `<`, after white space or a byte order mark at most.
			if (first && !startsLikeXml(chunk)) break;
			first = false;
			read += chunk.length;
			counter.xml(chunk);
		}
		counter.end();
	}
}

/** A chunk that is all white space may still be followed by markup. */
function startsLikeXml(bytes: Uint8Array): boolean {
	for (const byte of bytes) {
		if (byte === LESS) return true;
		if (byte > 0x20 && byte !== 0xef && byte !== 0xbb && byte !== 0xbf && byte < 0xfe) return false;
	}
	return true;
}
