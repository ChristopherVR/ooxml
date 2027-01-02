// How much a drawing of another document may bring (`carried-drawings.ts`). What is read is counted as
// it is read, so that neither many small files on the clipboard nor one that says little of what it
// unpacks to can take the time or the memory of the page.
import type JSZip from 'jszip';
import { decodeXmlPartText } from '../xml/decode';
import { declaredEntrySize } from '../opc/zip-limits';

/** More than any drawing has, and little enough for the memory of a page. */
export const MAX_PARTS = 100;
export const MAX_XML = 4 * 1024 * 1024;
export const MAX_TOTAL = 24 * 1024 * 1024;
/** Unpacked bytes, more than a picture and a workbook with all its sheets have. */
const MAX_UNPACKED = 7 * MAX_TOTAL;
/** More than an element of any drawing has. */
export const MAX_ATTRIBUTES = 200;
/** Namespaces that markup declares: each one is copied for every element in it that declares more. */
const MAX_NAMESPACES = 10_000;
/**
 * The time of a paste, in characters of markup that are read in it: about a second and a half for what
 * comes from another window, which fits dozens of SmartArt drawings. A copy made here has the page
 * open already and is allowed more.
 */
const MAX_WORK = { received: 16_000_000, own: 150_000_000 } as const;
/** What a tag, an attribute, a reference or an escape takes, against a character. */
const MARK = 64;
/** Bytes that are only looked through take the time of one character. */
const LOOKED_THROUGH = 4;
/** `&`, `%` and `\\`. */
const ESCAPES: ReadonlySet<number> = new Set([38, 37, 92]);
/** And `<` and `=`. */
const MARKS: ReadonlySet<number> = new Set([...ESCAPES, 60, 61]);

const tooMuch = (): never => {
	throw new Error('A drawing with too much in it.');
};

/** What is left of the limits: one for each drawing copied here, one for all that a paste brings. */
export class Allowance {
	/** Bytes that may still be unpacked. */
	private bytes: number;
	private work: number;
	private namespaces = MAX_NAMESPACES;

	/** `received` for what comes from another window, which unpacks to little more than was sent. */
	constructor(readonly received = false) {
		this.bytes = received ? 2 * MAX_TOTAL : MAX_UNPACKED;
		this.work = received ? MAX_WORK.received : MAX_WORK.own;
	}

	/** Bytes that are about to be unpacked. */
	unpack(count: number): void {
		// A smaller one may still fit.
		if (count > this.bytes || count > this.work * LOOKED_THROUGH) tooMuch();
		this.bytes -= count;
		this.work -= count / LOOKED_THROUGH;
	}

	/** The part `name`, of `limit` bytes at most. */
	async read(zip: JSZip, name: string, limit: number): Promise<Uint8Array> {
		const entry = zip.file(name);
		if (!entry) throw new Error(`No part ${name}.`);
		const size = declaredEntrySize(entry);
		if (size > limit) tooMuch();
		this.unpack(size);
		return entry.async('uint8array');
	}

	/** The markup of the part `name`. */
	async readText(zip: JSZip, name: string): Promise<string> {
		const text = decodeXmlPartText(await this.read(zip, name, MAX_XML));
		this.countMarks(text);
		return text;
	}

	/** Counts what is in `text` before it is read as markup. */
	countMarks(text: string): void {
		this.work -= text.length;
		if (this.work < 0) tooMuch();
		this.count(text, MARKS);
		this.namespaces -= text.split('xmlns').length - 1;
		if (this.namespaces < 0) tooMuch();
	}

	/** Counts only what has to be read in another way in `text`, which is searched. */
	countEscapes(text: string): void {
		this.count(text, ESCAPES);
	}

	private count(text: string, marks: ReadonlySet<number>): void {
		for (let at = 0; at < text.length; at++)
			if (marks.has(text.charCodeAt(at)) && (this.work -= MARK) < 0) tooMuch();
	}
}
