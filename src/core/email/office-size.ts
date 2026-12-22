// How much an attached Office file asks for, counted before a reader builds anything from it: a few
// kilobytes of ZIP can hold millions of empty paragraphs. The markup of every part is scanned as it
// inflates, whatever the parts are called, and the scan stops at the first limit passed.

import { openZip, streamEntryGuarded, type ZipLimits } from '../opc/zip-limits';
import { XML_UTF16_BE, XML_UTF8, xmlEncodingCode } from '../xml/xml-byte-order';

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

/** Printing the file took longer than one file may. */
export class OfficeTimeError extends Error {}

export function tooMuch(): never {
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
	/**
	 * Count the start tags in a piece of XML: the bytes of UTF-8, or the 16-bit units of UTF-16,
	 * whose bytes on their own would look like the ends of tags.
	 */
	xml(units: Uint8Array | Uint16Array, countText = true): void {
		const { names } = this.limits;
		const wide = units instanceof Uint16Array;
		let text = 0;
		for (const byte of units) {
			if (byte === LESS) {
				this.#name = '';
				this.#tag = true;
			} else if (!this.#tag) {
				// The later bytes of a UTF-8 character are not characters of their own.
				if (byte && (wide || (byte & 0xc0) !== 0x80)) text++;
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
		if (countText) this.characters(text);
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

/** One XML part in the pieces it inflates to, read in the encoding that its readers find in it. */
class XmlPart {
	#encoding: number | undefined;
	/** Bytes that wait for the next piece: the first two of the part, or half a unit. */
	#rest = new Uint8Array();
	/** `countText` is off for a part that starts like something else, such as a picture. */
	constructor(
		readonly counter: Counter,
		readonly countText = true,
	) {}
	add(piece: Uint8Array): void {
		let bytes = piece;
		if (this.#rest.length) {
			bytes = new Uint8Array(this.#rest.length + piece.length);
			bytes.set(this.#rest);
			bytes.set(piece, this.#rest.length);
			this.#rest = new Uint8Array();
		}
		if (this.#encoding === undefined && bytes.length < 2) {
			this.#rest = bytes.slice();
			return;
		}
		this.#encoding ??= xmlEncodingCode(bytes);
		if (this.#encoding === XML_UTF8) {
			this.counter.xml(bytes, this.countText);
			return;
		}
		const high = this.#encoding === XML_UTF16_BE ? 0 : 1;
		const units = new Uint16Array(bytes.length >> 1);
		for (let at = 0; at < units.length; at++)
			units[at] = (bytes[at * 2 + high]! << 8) | bytes[at * 2 + 1 - high]!;
		this.#rest = bytes.slice(units.length * 2);
		this.counter.xml(units, this.countText);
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
		if (startsLikeXml(bytes)) new XmlPart(counter).add(bytes);
		else counter.rtf(bytes);
		if (limits.text) counter.fields(bytes);
		return;
	}
	const zip = await openZip(bytes, limits.zip);
	let read = 0;
	for (const entry of Object.values(zip.files)) {
		if (entry.dir) continue;
		let part: XmlPart | undefined;
		for await (const chunk of streamEntryGuarded(entry, read, limits.zip)) {
			read += chunk.length;
			// A tolerant reader finds the tags behind whatever a part starts with, so all are
			// scanned. In 25 MB of random bytes about 75,000 pairs look like the start of a tag.
			(part ??= new XmlPart(counter, startsLikeXml(chunk))).add(chunk);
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
