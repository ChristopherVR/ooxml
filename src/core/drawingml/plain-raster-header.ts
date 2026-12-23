/**
 * The type and size of a GIF, BMP or WebP picture, from its first bytes. These are formats a
 * picture command may take in or measure, but not process; PNG and JPEG are read, and checked more
 * closely, by `picture-raster-header`.
 *
 * @module drawingml/plain-raster-header
 */
import { canEditRasterDimensions, MAX_PICTURE_EDIT_BYTES } from './jpeg-header';

export interface PlainRasterHeader {
	type: 'image/gif' | 'image/bmp' | 'image/webp';
	width: number;
	height: number;
	/** The picture has more than one frame. */
	animated?: true;
}

const FOUR = (text: string): number =>
	[...text].reduce((value, char) => value * 256 + char.charCodeAt(0), 0);

function webpSize(bytes: DataView): [number, number] | undefined {
	const uint24 = (at: number) => bytes.getUint16(at, true) + bytes.getUint8(at + 2) * 65536;
	switch (bytes.getUint32(12)) {
		case FOUR('VP8X'):
			return [uint24(24) + 1, uint24(27) + 1];
		case FOUR('VP8L'): {
			if (bytes.getUint8(20) !== 0x2f) return undefined;
			const size = bytes.getUint32(21, true);
			return [(size & 0x3fff) + 1, ((size >>> 14) & 0x3fff) + 1];
		}
		case FOUR('VP8 '):
			return [bytes.getUint16(26, true) & 0x3fff, bytes.getUint16(28, true) & 0x3fff];
		default:
			return undefined;
	}
}

/** Whether a GIF has a second frame; a file cut short counts as the frames before the cut. */
function gifMoves(bytes: DataView): boolean {
	const byte = (at: number) => (at < bytes.byteLength ? bytes.getUint8(at) : 0);
	const colorTable = (flags: number) => (flags & 0x80 ? 3 * 2 ** ((flags & 7) + 1) : 0);
	let at = 13 + colorTable(byte(10));
	let frames = 0;
	while (at < bytes.byteLength) {
		const block = byte(at);
		if (block === 0x2c) {
			if (++frames > 1) return true;
			at += 11 + colorTable(byte(at + 9));
		} else if (block === 0x21) {
			at += 2;
		} else {
			return false;
		}
		while (byte(at)) at += byte(at) + 1;
		at++;
	}
	return false;
}

/** `undefined` for another format, and for a picture over the limits of the picture commands. */
export function readPlainRasterHeader(buffer: ArrayBuffer): PlainRasterHeader | undefined {
	if (buffer.byteLength < 30 || buffer.byteLength > MAX_PICTURE_EDIT_BYTES) return undefined;
	const bytes = new DataView(buffer);
	let type: PlainRasterHeader['type'];
	let size: [number, number] | undefined;
	let animated = false;
	if (bytes.getUint32(0) === FOUR('GIF8')) {
		type = 'image/gif';
		size = [bytes.getUint16(6, true), bytes.getUint16(8, true)];
		animated = gifMoves(bytes);
	} else if (bytes.getUint16(0) === 0x424d) {
		type = 'image/bmp';
		size =
			bytes.getUint32(14, true) === 12
				? [bytes.getUint16(18, true), bytes.getUint16(20, true)]
				: // A negative height is a picture stored from the top down.
					[bytes.getInt32(18, true), Math.abs(bytes.getInt32(22, true))];
	} else if (bytes.getUint32(0) === FOUR('RIFF') && bytes.getUint32(8) === FOUR('WEBP')) {
		type = 'image/webp';
		size = webpSize(bytes);
		animated = bytes.getUint32(12) === FOUR('VP8X') && (bytes.getUint8(20) & 2) !== 0;
	} else {
		return undefined;
	}
	return size && canEditRasterDimensions(...size)
		? { type, width: size[0], height: size[1], ...(animated && { animated }) }
		: undefined;
}
