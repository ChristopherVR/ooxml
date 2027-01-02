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
/** Tags and attributes, which take far more time and memory than their bytes say. */
const MAX_MARKS = 1_000_000;
/** More than an element of any drawing has. */
export const MAX_ATTRIBUTES = 200;

const tooMuch = (): never => {
	throw new Error('A drawing with too much in it.');
};

/** What is left of the limits: one for each drawing copied here, one for all that a paste brings. */
export class Allowance {
	/** Bytes that may still be unpacked. */
	bytes: number;
	private marks = MAX_MARKS;

	/** `received` for what comes from another window, which unpacks to little more than was sent. */
	constructor(received = false) {
		this.bytes = received ? 2 * MAX_TOTAL : MAX_UNPACKED;
	}

	/** The part `name`, of `limit` bytes at most. */
	async read(zip: JSZip, name: string, limit: number): Promise<Uint8Array> {
		const entry = zip.file(name);
		if (!entry) throw new Error(`No part ${name}.`);
		if (declaredEntrySize(entry) > Math.min(limit, this.bytes)) tooMuch();
		const bytes = await entry.async('uint8array');
		this.bytes -= bytes.length;
		return bytes;
	}

	/** The markup of the part `name`. */
	async readText(zip: JSZip, name: string): Promise<string> {
		const text = decodeXmlPartText(await this.read(zip, name, MAX_XML));
		this.countMarks(text);
		return text;
	}

	/** Counts the tags and the attributes of `text` before they are read. */
	countMarks(text: string): void {
		for (let at = 0; at < text.length; at++) {
			const code = text.charCodeAt(at);
			if ((code === 60 || code === 61) && --this.marks < 0) tooMuch();
		}
	}
}
