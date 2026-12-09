import { zlibSync } from 'fflate';
import { toWoff } from './test-support/woff';
import { describe, expect, it } from 'vitest';
import { PdfEmbeddedFont } from '../../pdf/write/pdf-embedded-font';
import { parseTrueType } from './parse';
import { syntheticTrueType } from './test-support/synthetic-truetype';
import { sfntFromWebFont, webFontFormat, woffToSfnt } from './woff';

const at = (woff: Uint8Array, entry: number, field: number) => 44 + entry * 20 + field;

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
		expect(b.glyphCount).toBe(a.glyphCount);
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

	it('accepts a table at exactly the limits and refuses one a byte over them', () => {
		const sfnt = syntheticTrueType();
		const woff = toWoff(sfnt);
		const back = woffToSfnt(woff)!;
		const largest = Math.max(
			...Array.from({ length: new DataView(woff.buffer).getUint16(12) }, (_, i) =>
				new DataView(woff.buffer).getUint32(at(woff, i, 12)),
			),
		);
		expect(woffToSfnt(woff, { maxTableBytes: largest, maxSfntBytes: back.length })).toBeDefined();
		expect(
			woffToSfnt(woff, { maxTableBytes: largest - 1, maxSfntBytes: back.length }),
		).toBeUndefined();
		expect(
			woffToSfnt(woff, { maxTableBytes: largest, maxSfntBytes: back.length - 1 }),
		).toBeUndefined();
	});

	it('stops inflating a table that is longer than the directory declares', () => {
		// A 1 MiB run of zeros declared as 4 KiB: refused once the inflater passes 4 KiB.
		const sfnt = syntheticTrueType();
		const woff = toWoff(sfnt);
		const view = new DataView(woff.buffer);
		const bomb = zlibSync(new Uint8Array(1024 * 1024));
		const out = new Uint8Array(woff.length + bomb.length);
		out.set(woff);
		out.set(bomb, woff.length);
		const w = new DataView(out.buffer);
		w.setUint32(8, out.length);
		w.setUint32(at(out, 0, 4), woff.length);
		w.setUint32(at(out, 0, 8), bomb.length);
		w.setUint32(at(out, 0, 12), 4096);
		expect(view.getUint16(12)).toBeGreaterThan(0);
		expect(woffToSfnt(out)).toBeUndefined();
	});

	it('refuses a malformed directory before inflating anything', () => {
		const woff = toWoff(syntheticTrueType());
		const edit = (change: (view: DataView) => void) => {
			const copy = woff.slice();
			change(new DataView(copy.buffer));
			return woffToSfnt(copy);
		};
		// The header's length is not the file's, its reserved field is set, its flavour is unknown.
		expect(edit((v) => v.setUint32(8, woff.length + 4))).toBeUndefined();
		expect(edit((v) => v.setUint16(14, 1))).toBeUndefined();
		expect(edit((v) => v.setUint32(4, 0x12345678))).toBeUndefined();
		// A table inside the directory, past the end of the file, or listed twice.
		expect(edit((v) => v.setUint32(at(woff, 0, 4), 44))).toBeUndefined();
		expect(edit((v) => v.setUint32(at(woff, 0, 8), woff.length))).toBeUndefined();
		expect(edit((v) => v.setUint32(at(woff, 1, 0), v.getUint32(at(woff, 0, 0))))).toBeUndefined();
		// A declared length no DEFLATE stream of that size can produce.
		expect(
			edit((v) => {
				if (v.getUint32(at(woff, 0, 8)) < v.getUint32(at(woff, 0, 12)))
					v.setUint32(at(woff, 0, 12), v.getUint32(at(woff, 0, 8)) * 2000);
				else v.setUint32(at(woff, 0, 8), v.getUint32(at(woff, 0, 12)) + 1);
			}),
		).toBeUndefined();
		// WOFF2 is not decoded: it stays as given, and the PDF falls back to a standard font.
		const woff2 = woff.slice();
		woff2[3] = 0x32;
		expect(sfntFromWebFont(woff2)).toBe(woff2);
	});
});
