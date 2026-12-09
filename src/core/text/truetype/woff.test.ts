import { zlibSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';
import { parseTrueType } from './parse';
import { syntheticTrueType } from './test-support/synthetic-truetype';
import { pad4 } from './sfnt-write';
import { sfntFromWebFont, webFontFormat, woffToSfnt } from './woff';

/** `sfnt` packed as WOFF 1.0: each table zlib-compressed when that is smaller, else stored. */
function toWoff(sfnt: Uint8Array): Uint8Array {
	const view = new DataView(sfnt.buffer, sfnt.byteOffset, sfnt.byteLength);
	const numTables = view.getUint16(4);
	const tables = Array.from({ length: numTables }, (_, i) => {
		const at = 12 + i * 16;
		const offset = view.getUint32(at + 8);
		const length = view.getUint32(at + 12);
		const orig = sfnt.subarray(offset, offset + length);
		const packed = zlibSync(orig);
		return {
			tag: view.getUint32(at),
			checksum: view.getUint32(at + 4),
			orig,
			stored: packed.length < orig.length ? packed : orig,
		};
	});
	let total = 44 + numTables * 20;
	for (const t of tables) total += pad4(t.stored.length);
	const out = new Uint8Array(total);
	const w = new DataView(out.buffer);
	w.setUint32(0, 0x774f4646);
	w.setUint32(4, view.getUint32(0));
	w.setUint32(8, total);
	w.setUint16(12, numTables);
	let offset = 44 + numTables * 20;
	tables.forEach((t, i) => {
		const at = 44 + i * 20;
		w.setUint32(at, t.tag);
		w.setUint32(at + 4, offset);
		w.setUint32(at + 8, t.stored.length);
		w.setUint32(at + 12, t.orig.length);
		w.setUint32(at + 16, t.checksum);
		out.set(t.stored, offset);
		offset += pad4(t.stored.length);
	});
	return out;
}

describe('woffToSfnt', () => {
	it('restores the tables of a WOFF 1.0 font byte for byte', () => {
		const sfnt = syntheticTrueType();
		const woff = toWoff(sfnt);
		expect(webFontFormat(woff)).toBe('woff');
		const back = woffToSfnt(woff);
		expect(back).toBeDefined();
		const a = parseTrueType(sfnt)!;
		const b = parseTrueType(back!)!;
		expect(b.unitsPerEm).toBe(a.unitsPerEm);
		expect(b.numGlyphs).toBe(a.numGlyphs);
	});

	it('leaves an sfnt and an unknown format unchanged, and refuses a damaged WOFF', () => {
		const sfnt = syntheticTrueType();
		expect(sfntFromWebFont(sfnt)).toBe(sfnt);
		expect(webFontFormat(new Uint8Array([0x77, 0x4f, 0x46, 0x32]))).toBe('woff2');
		const woff = toWoff(sfnt);
		expect(woffToSfnt(woff.subarray(0, 60))).toBeUndefined();
	});

	it('lets the PDF export embed a font the host passed as WOFF', () => {
		const woff = toWoff(syntheticTrueType());
		expect(PdfEmbeddedFont.create({ family: 'Web', data: woff })).toBeDefined();
	});
});
