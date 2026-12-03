import { describe, expect, it } from 'vitest';
import { decodeFilters, PdfLimitError } from './filters';
import { lzwNoClearBytes } from './test-support/hostile-pdf';
import { PdfName, type PdfDict } from './objects';

/** A reference LZW encoder (ISO 32000-1 7.4.4): clears the table when it is full. */
function encode(data: Uint8Array, earlyChange: 0 | 1, clearAt = 4094): Uint8Array {
	const out: number[] = [];
	let buffer = 0;
	let bits = 0;
	let width = 9;
	const emit = (code: number) => {
		buffer = (buffer << width) | code;
		bits += width;
		while (bits >= 8) {
			out.push((buffer >> (bits - 8)) & 255);
			bits -= 8;
			buffer &= (1 << bits) - 1;
		}
	};
	let table = new Map<string, number>();
	let next = 258;
	const reset = () => {
		table = new Map();
		next = 258;
		width = 9;
	};
	emit(256);
	let current = '';
	for (const byte of data) {
		const candidate = current + String.fromCharCode(byte);
		if (candidate.length === 1 || table.has(candidate)) {
			current = candidate;
			continue;
		}
		emit(current.length === 1 ? current.charCodeAt(0) : table.get(current)!);
		table.set(candidate, next++);
		if (next + earlyChange > 1 << width && width < 12) width++;
		if (next >= clearAt) {
			emit(256);
			reset();
		}
		current = String.fromCharCode(byte);
	}
	if (current) emit(current.length === 1 ? current.charCodeAt(0) : table.get(current)!);
	emit(257);
	if (bits) out.push((buffer << (8 - bits)) & 255);
	return Uint8Array.from(out);
}

const dict = (early: number): PdfDict =>
	new Map<string, unknown>([
		['Filter', new PdfName('LZWDecode')],
		['DecodeParms', new Map([['EarlyChange', early]])],
	]) as unknown as PdfDict;

function sample(length: number, seed: number): Uint8Array {
	const out = new Uint8Array(length);
	let state = seed;
	for (let i = 0; i < length; i++) {
		state = (state * 1103515245 + 12345) & 0x7fffffff;
		out[i] = i % 7 < 4 ? 65 + (state % 3) : state >> 8;
	}
	return out;
}

describe('LZW decoding', () => {
	for (const early of [0, 1] as const)
		for (const length of [0, 1, 300, 20_000, 200_000])
			it(`round-trips ${length} bytes with EarlyChange ${early}`, () => {
				const data = sample(length, length + 1);
				const { bytes } = decodeFilters(encode(data, early), dict(early), 1 << 24);
				expect(Array.from(bytes)).toEqual(Array.from(data));
			});

	it('decodes a repeated byte through the code that is not in the table yet', () => {
		const data = new Uint8Array(5000).fill(7);
		expect(decodeFilters(encode(data, 1), dict(1), 1 << 24).bytes).toEqual(data);
	});

	it('stops at the size limit', () => {
		const data = new Uint8Array(100_000).fill(1);
		expect(() => decodeFilters(encode(data, 1), dict(1), 50_000)).toThrow(PdfLimitError);
	});

	it('reads a stream of millions of codes without a clear', () => {
		const body = lzwNoClearBytes(300_000);
		const { bytes } = decodeFilters(body, dict(1), 1 << 24);
		expect(bytes.length).toBe(300_000);
	});
});
