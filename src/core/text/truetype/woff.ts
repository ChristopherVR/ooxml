/**
 * WOFF 1.0 to sfnt (W3C WOFF File Format 1.0): a WOFF file is an sfnt whose tables are each
 * zlib-compressed (or stored when compression would not help), behind a 44-byte header and a
 * 20-byte table directory entry per table. Unpacking restores the original font file, so a web
 * font a host passes for the screen can also be measured, subset and embedded (in a PDF).
 * DOM-free. WOFF2 (Brotli plus table transforms) is not decoded here.
 */
import { unzlibSync } from 'fflate';
import { pad4 } from './sfnt-write';

const WOFF_SIGNATURE = 0x774f4646; // 'wOFF'
const WOFF2_SIGNATURE = 0x774f4632; // 'wOF2'
const HEADER = 44;
const ENTRY = 20;

/** The font format of `data` from its first four bytes. */
export function webFontFormat(data: Uint8Array): 'woff' | 'woff2' | 'other' {
	if (data.length < 4) return 'other';
	const tag = ((data[0]! << 24) | (data[1]! << 16) | (data[2]! << 8) | data[3]!) >>> 0;
	return tag === WOFF_SIGNATURE ? 'woff' : tag === WOFF2_SIGNATURE ? 'woff2' : 'other';
}

/**
 * The sfnt inside a WOFF 1.0 file, `undefined` when `data` is not WOFF 1.0 or is damaged (a
 * table outside the file, a stream that does not inflate to its declared length).
 */
export function woffToSfnt(data: Uint8Array): Uint8Array | undefined {
	if (webFontFormat(data) !== 'woff' || data.length < HEADER) return undefined;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const flavor = view.getUint32(4);
	const numTables = view.getUint16(12);
	if (numTables === 0 || HEADER + numTables * ENTRY > data.length) return undefined;
	const tables: { tag: number; checksum: number; bytes: Uint8Array }[] = [];
	for (let i = 0; i < numTables; i++) {
		const at = HEADER + i * ENTRY;
		const tag = view.getUint32(at);
		const offset = view.getUint32(at + 4);
		const compLength = view.getUint32(at + 8);
		const origLength = view.getUint32(at + 12);
		const checksum = view.getUint32(at + 16);
		if (offset + compLength > data.length || compLength > origLength) return undefined;
		const stored = data.subarray(offset, offset + compLength);
		let bytes: Uint8Array;
		if (compLength === origLength) bytes = stored;
		else {
			try {
				bytes = unzlibSync(stored);
			} catch {
				return undefined;
			}
			if (bytes.length !== origLength) return undefined;
		}
		tables.push({ tag, checksum, bytes });
	}
	// The sfnt directory lists tables by tag; the WOFF directory is already sorted, keep it so.
	tables.sort((a, b) => a.tag - b.tag);
	let entrySelector = 0;
	while (1 << (entrySelector + 1) <= numTables) entrySelector++;
	const searchRange = (1 << entrySelector) * 16;
	let total = 12 + numTables * 16;
	for (const t of tables) total += pad4(t.bytes.length);
	const out = new Uint8Array(total);
	const w = new DataView(out.buffer);
	w.setUint32(0, flavor);
	w.setUint16(4, numTables);
	w.setUint16(6, searchRange);
	w.setUint16(8, entrySelector);
	w.setUint16(10, numTables * 16 - searchRange);
	let offset = 12 + numTables * 16;
	tables.forEach((t, i) => {
		const at = 12 + i * 16;
		w.setUint32(at, t.tag);
		w.setUint32(at + 4, t.checksum);
		w.setUint32(at + 8, offset);
		w.setUint32(at + 12, t.bytes.length);
		out.set(t.bytes, offset);
		offset += pad4(t.bytes.length);
	});
	return out;
}

/** `data` as an sfnt when it is WOFF 1.0, otherwise unchanged (an sfnt, or a format left as is). */
export function sfntFromWebFont(data: Uint8Array): Uint8Array {
	return woffToSfnt(data) ?? data;
}
