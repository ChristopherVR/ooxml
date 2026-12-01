import type { DecodedRaster } from './raster-decode';
import { checkImageDimensions, RasterImageError, type ImageLimits } from './raster-image';

/** Inspect a Windows BMP file before passing it to a browser image decoder. */
export function inspectBmp(view: DataView, limits: ImageLimits): [number, number] {
	const { width, height } = readBmp(view, limits, true);
	return [width, height];
}

function readBmp(view: DataView, limits: ImageLimits, strict: boolean) {
	const invalid = () => new RasterImageError('invalid-image', 'Invalid or truncated BMP file.');
	if (view.byteLength < 26 || (strict && view.getUint32(2, true) !== view.byteLength))
		throw invalid();
	const pixels = view.getUint32(10, true);
	const header = view.getUint32(14, true);
	if (header + 14 > view.byteLength || pixels < header + 14) throw invalid();
	if (![12, 40, 52, 56, 108, 124].includes(header))
		throw new RasterImageError('unsupported-image', 'Unsupported BMP header.');
	const core = header === 12;
	const width = core ? view.getUint16(18, true) : view.getInt32(18, true);
	const signedHeight = core ? view.getUint16(20, true) : view.getInt32(22, true);
	const height = Math.abs(signedHeight);
	const depth = view.getUint16(core ? 24 : 28, true);
	const compression = core ? 0 : view.getUint32(30, true);
	if (width <= 0 || view.getUint16(core ? 22 : 26, true) !== 1) throw invalid();
	checkImageDimensions(width, height, limits);
	if (
		![1, 4, 8, 16, 24, 32].includes(depth) ||
		(compression !== 0 && !(compression === 3 && [16, 32].includes(depth) && !core))
	)
		throw new RasterImageError('unsupported-image', 'Unsupported BMP pixel format or compression.');
	const colors = depth <= 8 ? (core ? 0 : view.getUint32(46, true)) || 2 ** depth : 0;
	const maskBytes = compression === 3 && header === 40 ? 12 : 0;
	const palette = 14 + header + maskBytes;
	const paletteEntrySize = core ? 3 : 4;
	const stride = Math.ceil((width * depth) / 32) * 4;
	if (
		colors > 2 ** depth ||
		pixels < palette + colors * paletteEntrySize ||
		stride * height > view.byteLength - pixels
	)
		throw invalid();
	if (strict && header === 124 && (view.getUint32(126, true) || view.getUint32(130, true)))
		throw new RasterImageError('unsupported-image', 'BMP color profiles are unsupported.');
	return {
		width,
		height,
		depth,
		compression,
		pixels,
		stride,
		topDown: signedHeight < 0,
		palette,
		paletteEntrySize,
		colors,
	};
}

function bmpChannels(view: DataView, depth: number, compression: number) {
	const masks =
		compression === 3
			? [view.getUint32(54, true), view.getUint32(58, true), view.getUint32(62, true)]
			: [0x7c00, 0x03e0, 0x001f];
	let used = 0;
	return masks.map((mask) => {
		const shift = 31 - Math.clz32(mask & -mask);
		const max = mask >>> shift;
		if (!mask || mask >= 2 ** depth || used & mask || max & (max + 1))
			throw new RasterImageError('invalid-image', 'Invalid BMP color masks.');
		used |= mask;
		return (value: number) => Math.round((((value & mask) >>> shift) * 255) / max);
	});
}

/** Decode uncompressed or RGB bitfield BMP pixels, including indexed Windows and OS/2 BMPs. */
export function decodeBmp(bytes: Uint8Array, limits: ImageLimits): DecodedRaster | undefined {
	if (bytes[0] !== 0x42 || bytes[1] !== 0x4d || bytes.length > limits.maxImageBytes)
		return undefined;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	try {
		const bmp = readBmp(view, limits, false);
		const { width, height, depth, compression, pixels, stride } = bmp;
		const channels =
			depth === 16 || compression === 3 ? bmpChannels(view, depth, compression) : undefined;
		const rgb = new Uint8Array(width * height * 3);
		let target = 0;
		for (let y = 0; y < height; y++) {
			const row = pixels + (bmp.topDown ? y : height - 1 - y) * stride;
			for (let x = 0; x < width; x++) {
				const bit = x * depth;
				const at = row + (bit >>> 3);
				if (channels) {
					const value = depth === 16 ? view.getUint16(at, true) : view.getUint32(at, true);
					for (const channel of channels) rgb[target++] = channel(value);
				} else {
					let source = at;
					if (depth <= 8) {
						const index = (bytes[at]! >>> (8 - depth - (bit & 7))) & ((1 << depth) - 1);
						if (index >= bmp.colors) return undefined;
						source = bmp.palette + index * bmp.paletteEntrySize;
					}
					rgb[target++] = bytes[source + 2]!;
					rgb[target++] = bytes[source + 1]!;
					rgb[target++] = bytes[source]!;
				}
			}
		}
		return { width, height, rgb };
	} catch (error) {
		if (!(error instanceof RasterImageError)) throw error;
		return undefined;
	}
}
