// Compressed RTF ([MS-OXRTFCP]), the `PidTagRtfCompressed` body of an Outlook message: a 16-byte
// header (compressed size, raw size, `LZFu` or `MELA`, CRC) and LZ77 runs over a 4 KiB dictionary
// that starts with a fixed RTF prefix.

import type { EmailBudget } from './limits';

const PREFIX =
	'{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript ' +
	'\\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par ' +
	'\\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx';
const COMPRESSED = 0x75465a4c; // 'LZFu'
const UNCOMPRESSED = 0x414c454d; // 'MELA'

let crcTable: Uint32Array | undefined;

/** The [MS-OXRTFCP] 2.1.3.2 CRC: CRC-32's table, with no initial or final inversion. */
export function rtfCompressedCrc(bytes: Uint8Array, from = 0): number {
	if (!crcTable) {
		crcTable = new Uint32Array(256);
		for (let n = 0; n < 256; n++) {
			let c = n;
			for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
			crcTable[n] = c >>> 0;
		}
	}
	let crc = 0;
	for (let i = from; i < bytes.length; i++)
		crc = (crcTable[(crc ^ bytes[i]!) & 0xff]! ^ (crc >>> 8)) >>> 0;
	return crc;
}

export interface DecompressedRtf {
	bytes: Uint8Array;
	/** Set when the stored CRC or sizes disagree with the data. The bytes are still returned. */
	warning?: string;
}

/** Decompress a `PidTagRtfCompressed` stream. Throws on a malformed header. */
export function decompressRtf(input: Uint8Array, budget: EmailBudget): DecompressedRtf {
	if (input.length < 16) throw new Error('The compressed RTF header is truncated.');
	const view = new DataView(input.buffer, input.byteOffset, input.byteLength);
	const compSize = view.getUint32(0, true);
	const rawSize = view.getUint32(4, true);
	const type = view.getUint32(8, true);
	const crc = view.getUint32(12, true);
	budget.rtf(rawSize);
	const end = Math.min(input.length, compSize + 4);
	let warning = compSize + 4 > input.length ? 'The compressed RTF body is truncated.' : undefined;
	if (type === UNCOMPRESSED) {
		budget.decoded(rawSize);
		return { bytes: input.slice(16, Math.min(end, 16 + rawSize)), ...(warning && { warning }) };
	}
	if (type !== COMPRESSED) throw new Error('The RTF body uses an unknown compression.');
	const data = input.subarray(0, end);
	if (rtfCompressedCrc(data, 16) !== crc) warning ??= 'The compressed RTF body fails its CRC.';
	budget.decoded(rawSize);
	const dictionary = new Uint8Array(4096);
	for (let i = 0; i < PREFIX.length; i++) dictionary[i] = PREFIX.charCodeAt(i);
	let write = PREFIX.length;
	const out = new Uint8Array(rawSize);
	let length = 0;
	let at = 16;
	decode: while (at < data.length) {
		const control = data[at++]!;
		for (let bit = 0; bit < 8; bit++) {
			if (at >= data.length) break decode;
			if (!(control & (1 << bit))) {
				const byte = data[at++]!;
				dictionary[write] = byte;
				write = (write + 1) & 0xfff;
				if (length >= rawSize) break decode;
				out[length++] = byte;
				continue;
			}
			if (at + 1 >= data.length) break decode;
			const reference = (data[at]! << 8) | data[at + 1]!;
			at += 2;
			const offset = reference >> 4;
			if (offset === write) break decode;
			const count = (reference & 0xf) + 2;
			for (let i = 0; i < count; i++) {
				const byte = dictionary[(offset + i) & 0xfff]!;
				dictionary[write] = byte;
				write = (write + 1) & 0xfff;
				if (length >= rawSize) break decode;
				out[length++] = byte;
			}
		}
	}
	if (length !== rawSize) warning ??= 'The compressed RTF body is shorter than it declares.';
	return { bytes: out.subarray(0, length), ...(warning && { warning }) };
}
