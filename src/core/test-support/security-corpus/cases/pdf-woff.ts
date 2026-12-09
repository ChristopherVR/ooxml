import { PdfEmbeddedFont } from '../../../pdf/write/pdf-embedded-font';
import type { SecurityCase } from '../case';

/**
 * A zlib stream of one fixed-Huffman block: a zero byte, then `repeats` copies of the previous 258
 * bytes (13 bits each), so a few MiB inflate to about a gigabyte of zeros.
 */
function zeroBomb(repeats: number): Uint8Array {
	const out = new Uint8Array(2 + Math.ceil((3 + 8 + repeats * 13 + 7) / 8) + 1);
	out[0] = 0x78;
	out[1] = 0x01;
	let bit = 16;
	const put = (value: number, count: number) => {
		for (let i = 0; i < count; i++, bit++) if ((value >> i) & 1) out[bit >> 3]! |= 1 << (bit & 7);
	};
	// Huffman codes go most significant bit first.
	const code = (value: number, count: number) => {
		for (let i = count - 1; i >= 0; i--) put((value >> i) & 1, 1);
	};
	put(1, 1); // final block
	put(1, 2); // fixed Huffman codes
	code(0b00110000, 8); // literal 0
	for (let i = 0; i < repeats; i++) {
		code(0b11000101, 8); // length 258
		code(0, 5); // distance 1
	}
	code(0, 7); // end of block
	return out;
}

const DECLARED = 8 * 1024 * 1024;

/** A WOFF 1.0 file of one `glyf` table that declares 8 MiB, more than the stream's own size, but inflates to `repeats` * 258 bytes. */
function woffBomb(repeats: number): Uint8Array {
	const stream = zeroBomb(repeats);
	const out = new Uint8Array(64 + stream.length);
	const w = new DataView(out.buffer);
	w.setUint32(0, 0x774f4646);
	w.setUint32(4, 0x00010000);
	w.setUint32(8, out.length);
	w.setUint16(12, 1);
	w.setUint32(16, 12 + 16 + DECLARED);
	w.setUint32(44, 0x676c7966);
	w.setUint32(48, 64);
	w.setUint32(52, stream.length);
	w.setUint32(56, DECLARED);
	out.set(stream, 64);
	return out;
}

// A host's WOFF font is unpacked before the PDF export embeds it: a table whose stream inflates
// far past the size the directory declares must stop at that size, not exhaust memory.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a WOFF table inflating past its declared length is refused at that length',
		limits: { ms: 600, heapMb: 128 },
		run() {
			const font = PdfEmbeddedFont.create({ family: 'Web', data: woffBomb(4_000_000) });
			return { embedded: font !== undefined };
		},
		expected: { embedded: false },
	},
];
