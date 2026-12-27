// The pixels a browser has to decode for the pictures inside a metafile's SVG.

import { VISIO_METAFILE_PIXELS } from './picture-memory';

/** The size in the first frame header of a JPEG, or 0 without one: then nothing can decode it. */
function jpegPixels(bytes: Uint8Array): number {
	const word = (at: number) => (bytes[at]! << 8) | bytes[at + 1]!;
	for (let at = 2; at + 9 < bytes.length;) {
		const marker = bytes[at + 1]!;
		// Decoders skip what stands between two segments, and fill bytes.
		if (bytes[at] !== 0xff || marker === 0xff || marker <= 0x01) at++;
		else if (marker >= 0xd0 && marker <= 0xd8) at += 2;
		else if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker))
			return word(at + 5) * word(at + 7);
		else at += 2 + word(at + 2);
	}
	return 0;
}

function webpPixels(view: DataView): number {
	const uint24 = (at: number) => view.getUint16(at, true) + view.getUint8(at + 2) * 65536;
	const kind = view.getUint32(12);
	if (kind === 0x56503858) return (uint24(24) + 1) * (uint24(27) + 1);
	if (kind === 0x5650384c) {
		const size = view.getUint32(21, true);
		return ((size & 0x3fff) + 1) * (((size >>> 14) & 0x3fff) + 1);
	}
	return (view.getUint16(26, true) & 0x3fff) * (view.getUint16(28, true) & 0x3fff);
}

/**
 * The pixels of a picture file by its signature, which browsers go by as well, whatever its declared
 * type. A kind the converter does not write counts as too many.
 */
export function rasterPixels(bytes: Uint8Array): number {
	if (bytes.length < 30) return 0;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const start = view.getUint32(0);
	if (start === 0x89504e47) return view.getUint32(16) * view.getUint32(20);
	if (start >>> 16 === 0xffd8) return jpegPixels(bytes);
	if (start === 0x47494638) return view.getUint16(6, true) * view.getUint16(8, true);
	if (start >>> 16 === 0x424d)
		return view.getUint32(14, true) === 12
			? view.getUint16(18, true) * view.getUint16(20, true)
			: Math.abs(view.getInt32(18, true) * view.getInt32(22, true));
	if (start === 0x52494646 && view.getUint32(8) === 0x57454250) return webpPixels(view);
	return Infinity;
}

/** Adds up the different `data:` pictures of one metafile. */
export class MetafilePixels {
	total = 0;
	private readonly seen = new Set<string>();

	/** False once there are too many. */
	add(address: string): boolean {
		if (!address.startsWith('data:') || this.seen.has(address)) return true;
		this.seen.add(address);
		let text: string;
		try {
			text = atob(address.slice(address.indexOf(',') + 1));
		} catch {
			// No browser reads it either.
			return true;
		}
		const bytes = new Uint8Array(text.length);
		for (let at = 0; at < text.length; at++) bytes[at] = text.charCodeAt(at);
		this.total += rasterPixels(bytes);
		return this.total <= VISIO_METAFILE_PIXELS.metafile;
	}
}
