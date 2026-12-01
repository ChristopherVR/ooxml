import type { DecodedRaster } from './raster-decode';
import { RASTER_IMAGE_LIMITS } from './raster-image';

function dimensionsFit(width: number, height: number): boolean {
	return (
		width > 0 &&
		height > 0 &&
		width <= RASTER_IMAGE_LIMITS.maxDimension &&
		height <= RASTER_IMAGE_LIMITS.maxDimension &&
		width * height <= RASTER_IMAGE_LIMITS.maxPixels
	);
}

/** Uncompressed Windows BMP with 24-bit BGR or 32-bit BGRX pixels. */
export function decodeBmp(bytes: Uint8Array): DecodedRaster | undefined {
	if (bytes.length < 54 || bytes[0] !== 0x42 || bytes[1] !== 0x4d) return undefined;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const offset = view.getUint32(10, true);
	const headerSize = view.getUint32(14, true);
	const width = view.getInt32(18, true);
	const encodedHeight = view.getInt32(22, true);
	const height = Math.abs(encodedHeight);
	const bits = view.getUint16(28, true);
	if (
		headerSize < 40 ||
		offset < 14 + headerSize ||
		view.getUint16(26, true) !== 1 ||
		(bits !== 24 && bits !== 32) ||
		view.getUint32(30, true) !== 0 ||
		!dimensionsFit(width, height)
	)
		return undefined;
	const channels = bits / 8;
	const stride = Math.ceil((width * channels) / 4) * 4;
	if (offset + stride * height > bytes.length) return undefined;
	const rgb = new Uint8Array(width * height * 3);
	for (let y = 0; y < height; y++) {
		let source = offset + (encodedHeight < 0 ? y : height - y - 1) * stride;
		let target = y * width * 3;
		for (let x = 0; x < width; x++, source += channels) {
			rgb[target++] = bytes[source + 2]!;
			rgb[target++] = bytes[source + 1]!;
			rgb[target++] = bytes[source]!;
		}
	}
	return { width, height, rgb };
}

/** First image of a baseline, uncompressed, strip-based 8-bit RGB or grayscale TIFF. */
export function decodeBaselineTiff(bytes: Uint8Array): DecodedRaster | undefined {
	if (bytes.length < 14) return undefined;
	const little = bytes[0] === 0x49 && bytes[1] === 0x49;
	if (!little && !(bytes[0] === 0x4d && bytes[1] === 0x4d)) return undefined;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const short = (at: number) => view.getUint16(at, little);
	const long = (at: number) => view.getUint32(at, little);
	if (short(2) !== 42) return undefined;
	const directory = long(4);
	if (directory < 8 || directory + 2 > bytes.length) return undefined;
	const count = short(directory);
	if (directory + 2 + count * 12 + 4 > bytes.length || count > 1024) return undefined;
	const tags = new Map<number, number>();
	for (let at = directory + 2; at < directory + 2 + count * 12; at += 12) tags.set(short(at), at);
	const values = (tag: number, max: number): number[] | undefined => {
		const at = tags.get(tag);
		if (at === undefined) return undefined;
		const type = short(at + 2);
		const count = long(at + 4);
		const width = type === 3 ? 2 : type === 4 ? 4 : 0;
		if (!width || !count || count > max) return undefined;
		const size = width * count;
		const position = size <= 4 ? at + 8 : long(at + 8);
		if (position + size > bytes.length) return undefined;
		return Array.from({ length: count }, (_, index) =>
			width === 2 ? short(position + index * 2) : long(position + index * 4),
		);
	};
	const scalar = (tag: number, fallback: number) => values(tag, 1)?.[0] ?? fallback;
	const width = scalar(256, 0);
	const height = scalar(257, 0);
	const photo = scalar(262, -1);
	const samples = scalar(277, 1);
	const bits = values(258, 4);
	if (
		!dimensionsFit(width, height) ||
		scalar(259, 1) !== 1 ||
		scalar(274, 1) !== 1 ||
		scalar(284, 1) !== 1 ||
		!(photo === 2 ? samples === 3 : (photo === 0 || photo === 1) && samples === 1) ||
		bits?.length !== samples ||
		bits.some((value) => value !== 8)
	)
		return undefined;
	const rowsPerStrip = scalar(278, height);
	if (!rowsPerStrip) return undefined;
	const strips = Math.ceil(height / rowsPerStrip);
	const offsets = values(273, strips);
	const lengths = values(279, strips);
	if (offsets?.length !== strips || lengths?.length !== strips) return undefined;
	const rgb = new Uint8Array(width * height * 3);
	for (let index = 0; index < strips; index++) {
		const firstRow = index * rowsPerStrip;
		const pixels = Math.min(rowsPerStrip, height - firstRow) * width;
		const start = offsets[index]!;
		const end = start + pixels * samples;
		if (pixels * samples > lengths[index]! || end > bytes.length) return undefined;
		const data = bytes.subarray(start, end);
		const target = firstRow * width * 3;
		if (samples === 3) rgb.set(data, target);
		else
			for (let pixel = 0; pixel < pixels; pixel++) {
				const gray = photo === 0 ? 255 - data[pixel]! : data[pixel]!;
				rgb.fill(gray, target + pixel * 3, target + pixel * 3 + 3);
			}
	}
	return { width, height, rgb };
}
