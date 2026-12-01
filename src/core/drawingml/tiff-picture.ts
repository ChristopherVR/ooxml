import { checkImageDimensions, RasterImageError, type ImageLimits } from './raster-image';
import type { DecodedRaster } from './raster-decode';
import { encodePng } from './raster-encode';
import { readTiffSegment, undoTiffPredictor, type TiffFaxOptions } from './tiff-compression';
import type { TiffJpeg } from './tiff-jpeg';

const TAG_SIZES = [0, 1, 1, 2, 4, 8, 1, 1, 2, 4, 8, 4, 8, 4] as const;
const TIFF_TAGS = new Set([
	256, 257, 258, 259, 262, 266, 273, 274, 277, 278, 279, 284, 292, 293, 317, 320, 322, 323, 324,
	325, 338, 339, 513, 514,
]);
const MAX_STRIPS = 2048;
const invalid = (message: string): never => {
	throw new RasterImageError('invalid-image', message);
};
const unsupported = (): never => {
	throw new RasterImageError('unsupported-image', 'Unsupported TIFF layout or pixel format.');
};

export function hasTiffSignature(view: DataView): boolean {
	return view.byteLength >= 4 && [0x49492a00, 0x4d4d002a].includes(view.getUint32(0));
}

function readTags(view: DataView, firstImageOnly: boolean) {
	if (view.byteLength < 8) invalid('Truncated TIFF header.');
	const little = view.getUint16(0) === 0x4949;
	const word = (at: number) => view.getUint16(at, little);
	const long = (at: number) => view.getUint32(at, little);
	const offset = long(4);
	if (offset < 8 || offset > view.byteLength - 2) invalid('Invalid TIFF directory offset.');
	const count = word(offset);
	const end = offset + 2 + count * 12;
	if (end + 4 > view.byteLength) invalid('Truncated TIFF directory.');
	if (count > 256 || (!firstImageOnly && long(end) !== 0)) unsupported();
	const tags = new Map<number, number[]>();
	let jpegTables: Uint8Array | undefined;
	for (let at = offset + 2; at < end; at += 12) {
		const tag = word(at);
		const type = word(at + 2);
		const size = TAG_SIZES[type];
		const items = long(at + 4);
		const length = (size ?? 0) * items;
		const start = length > 4 ? long(at + 8) : at + 8;
		if (!size || !items || start < 8 || length > view.byteLength - start)
			invalid('Invalid TIFF directory field range.');
		if (tag === 347) {
			if (type !== 7 || length > 65536 || jpegTables) invalid('Invalid TIFF JPEG tables.');
			jpegTables = new Uint8Array(view.buffer, view.byteOffset + start, length);
		}
		if (!TIFF_TAGS.has(tag)) continue;
		if ((type !== 3 && type !== 4) || items > MAX_STRIPS || tags.has(tag))
			invalid('Invalid TIFF image field.');
		tags.set(
			tag,
			Array.from({ length: items }, (_, i) =>
				type === 3 ? word(start + i * 2) : long(start + i * 4),
			),
		);
	}
	return { tags, jpegTables };
}

export interface TiffPicture {
	pixelWidth: number;
	pixelHeight: number;
	samples: number;
	bits: number[];
	photometric: number;
	palette: number[];
	predictor: number;
	alpha: number;
	stride: number;
	strips: { encoded: Uint8Array; decodedSize: number }[];
	tiles?: { across: number; rows: number; stride: number };
	fax?: TiffFaxOptions;
	jpeg?: TiffJpeg;
	/** Word order for 16-bit unsigned samples. */
	littleEndian?: boolean;
	planar?: boolean;
	compression: number;
}

/** Validate a strip or tile TIFF image and its compressed data before decoding pixels. */
export function inspectTiff(
	view: DataView,
	limits: ImageLimits,
	{ firstImageOnly = false }: { firstImageOnly?: boolean } = {},
): TiffPicture {
	const { tags, jpegTables } = readTags(view, firstImageOnly);
	const single = (tag: number, fallback = 0): number => {
		const entry = tags.get(tag);
		if (!entry) return fallback;
		if (entry.length !== 1) invalid('Expected a scalar TIFF image field.');
		return entry[0]!;
	};
	const pixelWidth = single(256);
	const pixelHeight = single(257);
	checkImageDimensions(pixelWidth, pixelHeight, limits);
	const samples = single(277, 1);
	const bits = tags.get(258) ?? [1];
	const compression = single(259, 1);
	const photometric = single(262, -1);
	const predictor = single(317, 1);
	const fillOrder = single(266, 1);
	const faxCompression = [2, 3, 4].includes(compression);
	const faxFlags = single(compression === 3 ? 292 : 293);
	const alpha = single(338, 0);
	const palette = tags.get(320) ?? [];
	const depth = bits[0]!;
	const oldJpeg = compression === 6;
	const jpeg = oldJpeg || compression === 7;
	const sampleFormat = tags.get(339) ?? [1];
	const planarConfiguration = single(284, 1);
	const planar = planarConfiguration === 2 && samples > 1;
	const segmentSamples = planar ? 1 : samples;
	const supportedColor = jpeg
		? depth === 8 &&
			predictor === 1 &&
			((photometric === 1 && samples === 1) || ([2, 6].includes(photometric) && samples === 3))
		: ((photometric === 0 || photometric === 1) &&
				samples === 1 &&
				[1, 2, 4, 8, 16].includes(depth)) ||
			(photometric === 2 &&
				(depth === 8 || depth === 16) &&
				(samples === 3 || (samples === 4 && [1, 2].includes(alpha)))) ||
			(photometric === 3 &&
				samples === 1 &&
				[1, 2, 4, 8].includes(depth) &&
				palette.length === 3 * (1 << depth));
	if (
		!supportedColor ||
		bits.length !== samples ||
		bits.some((value) => value !== depth) ||
		sampleFormat.some((value) => value !== 1) ||
		![1, 2].includes(planarConfiguration) ||
		(planar && jpeg) ||
		(fillOrder !== 1 && !(faxCompression && fillOrder === 2)) ||
		single(274, 1) !== 1 ||
		(!jpeg && !faxCompression && ![1, 5, 8, 32773, 32946].includes(compression)) ||
		(faxCompression &&
			(depth !== 1 ||
				![0, 1].includes(photometric) ||
				(compression === 3 ? ![0, 1, 4, 5].includes(faxFlags) : faxFlags !== 0))) ||
		(predictor !== 1 && (predictor !== 2 || (depth !== 8 && depth !== 16)))
	)
		unsupported();
	const tiled = [322, 323, 324, 325].some((tag) => tags.has(tag));
	// Some old-JPEG TIFFs contain a complete interchange JPEG. The other old
	// layouts reconstruct a JPEG from obsolete per-strip tables and offsets.
	if (oldJpeg && tiled) unsupported();
	const offsets = tags.get(oldJpeg ? 513 : tiled ? 324 : 273) ?? [];
	const sizes = tags.get(oldJpeg ? 514 : tiled ? 325 : 279) ?? [];
	const rows = oldJpeg ? pixelHeight : single(278, pixelHeight);
	const stride = Math.ceil((pixelWidth * samples * depth) / 8);
	const tileWidth = single(322);
	const tileHeight = single(323);
	let tiles: TiffPicture['tiles'];
	if (tiled) {
		if (
			!tileWidth ||
			!tileHeight ||
			tileWidth % 16 ||
			tileHeight % 16 ||
			tags.has(273) ||
			tags.has(279)
		)
			unsupported();
		const across = Math.ceil(pixelWidth / tileWidth);
		checkImageDimensions(
			across * tileWidth,
			Math.ceil(pixelHeight / tileHeight) * tileHeight,
			limits,
		);
		tiles = { across, rows: tileHeight, stride: (tileWidth * segmentSamples * depth) / 8 };
	}
	const expected = tiles
		? tiles.across * Math.ceil(pixelHeight / tiles.rows)
		: Math.ceil(pixelHeight / rows);
	if (
		!rows ||
		offsets.length !== expected * (planar ? samples : 1) ||
		offsets.length !== sizes.length
	)
		invalid('Invalid TIFF strip count.');
	const fax: TiffFaxOptions | undefined = faxCompression
		? {
				k: compression === 4 ? -1 : compression === 3 ? faxFlags & 1 : 0,
				columns: tiles ? tileWidth : pixelWidth,
				encodedByteAlign: compression === 2,
				blackIs1: photometric === 0,
				reverseBits: fillOrder === 2,
			}
		: undefined;
	const ranges = offsets.map((start, i) => ({ start, end: start + sizes[i]! }));
	ranges.sort((a, b) => a.start - b.start);
	let end = 8;
	for (const range of ranges) {
		if (range.start < end || range.end === range.start || range.end > view.byteLength)
			invalid('Invalid or overlapping TIFF strip range.');
		end = range.end;
	}
	const strips = offsets.map((offset, i) => {
		const encoded = new Uint8Array(view.buffer, view.byteOffset + offset, sizes[i]);
		const decodedSize = tiles
			? tiles.stride * tiles.rows
			: (stride / (planar ? samples : 1)) * Math.min(rows, pixelHeight - (i % expected) * rows);
		if (!jpeg) readTiffSegment(encoded, decodedSize, compression, fax);
		return { encoded, decodedSize };
	});
	return {
		pixelWidth,
		pixelHeight,
		samples,
		bits,
		photometric,
		palette,
		predictor,
		alpha,
		stride,
		strips,
		...(tiles ? { tiles } : {}),
		...(fax ? { fax } : {}),
		...(depth === 16 ? { littleEndian: view.getUint16(0) === 0x4949 } : {}),
		...(planar ? { planar } : {}),
		...(jpeg
			? {
					jpeg: {
						tables: oldJpeg ? undefined : jpegTables,
						blockWidth: tiles ? tileWidth : pixelWidth,
						blockHeight: tiles ? tileHeight : Math.min(rows, pixelHeight),
						across: tiles?.across ?? 1,
						limits,
					},
				}
			: {}),
		compression,
	};
}

/** Decode validated strips into the packed samples of the first image. */
function decodeTiffStrips(picture: TiffPicture): Uint8Array {
	const { pixelHeight: height, stride, samples, tiles, planar } = picture;
	const data = new Uint8Array(stride * height);
	const planeCount = planar ? samples : 1;
	const planeStride = stride / planeCount;
	const perPlane = picture.strips.length / planeCount;
	const sampleSize = picture.littleEndian === undefined ? 1 : 2;
	const rowsPerStrip = tiles?.rows ?? picture.strips[0]!.decodedSize / planeStride;
	let at = 0;
	for (const [index, { encoded, decodedSize }] of picture.strips.entries()) {
		const output =
			tiles || planar ? new Uint8Array(decodedSize) : data.subarray(at, at + decodedSize);
		readTiffSegment(encoded, decodedSize, picture.compression, picture.fax, output);
		const pitch = tiles?.stride ?? planeStride;
		if (picture.predictor === 2)
			undoTiffPredictor(output, pitch, planar ? 1 : samples, picture.littleEndian);
		if (tiles || planar) {
			const across = tiles?.across ?? 1;
			const block = index % perPlane;
			const left = (block % across) * pitch;
			const top = Math.floor(block / across) * rowsPerStrip;
			const columns = Math.min(pitch, planeStride - left);
			const rows = Math.min(decodedSize / pitch, height - top);
			const plane = Math.floor(index / perPlane);
			for (let y = 0; y < rows; y++) {
				const dest = (top + y) * stride + left * planeCount;
				if (planar) {
					for (let x = 0; x < columns; x += sampleSize)
						for (let b = 0; b < sampleSize; b++)
							data[dest + x * samples + plane * sampleSize + b] = output[y * pitch + x + b]!;
				} else data.set(output.subarray(y * pitch, y * pitch + columns), dest);
			}
		}
		at += decodedSize;
	}
	return data;
}

function decodeTiffSamples(picture: TiffPicture, data: Uint8Array): DecodedRaster {
	const { pixelWidth: width, pixelHeight: height, photometric, samples, littleEndian } = picture;
	const pixels = width * height;
	const rgb = new Uint8Array(pixels * 3);
	const alpha = samples === 4 ? new Uint8Array(pixels) : undefined;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const wide = littleEndian !== undefined;
	const max = wide ? 65535 : 255;
	const read = wide ? (i: number) => view.getUint16(i * 2, littleEndian) : (i: number) => data[i]!;
	for (let pixel = 0; pixel < pixels; pixel++) {
		const at = pixel * samples;
		const a = alpha ? read(at + 3) : max;
		if (alpha) alpha[pixel] = Math.round((a * 255) / max);
		const scale = 255 / (picture.alpha === 1 && a > 0 ? a : max);
		for (let channel = 0; channel < 3; channel++) {
			const sample = read(at + (samples === 1 ? 0 : channel));
			rgb[pixel * 3 + channel] = Math.min(
				255,
				Math.round((photometric === 0 ? max - sample : sample) * scale),
			);
		}
	}
	return { width, height, rgb, ...(alpha ? { alpha } : {}) };
}

function decodeIndexedTiff(picture: TiffPicture, data: Uint8Array): DecodedRaster {
	const { pixelWidth: width, pixelHeight: height, stride, photometric, palette } = picture;
	const depth = picture.bits[0]!;
	const colors = 1 << depth;
	const mask = colors - 1;
	const rgb = new Uint8Array(width * height * 3);
	for (let y = 0; y < height; y++) {
		for (let x = 0; x < width; x++) {
			const bit = x * depth;
			const sample = (data[y * stride + (bit >>> 3)]! >>> (8 - depth - (bit & 7))) & mask;
			const target = (y * width + x) * 3;
			if (photometric === 3) {
				for (let channel = 0; channel < 3; channel++)
					rgb[target + channel] = palette[channel * colors + sample]! >>> 8;
			} else {
				const gray = ((photometric === 0 ? mask - sample : sample) * 255) / mask;
				rgb.fill(gray, target, target + 3);
			}
		}
	}
	return { width, height, rgb };
}

/** Convert validated TIFF samples to the RGB and alpha planes the exporters use. */
export async function decodeTiffPicture(picture: TiffPicture): Promise<DecodedRaster> {
	if (picture.jpeg) {
		const { decodeTiffJpeg } = await import('./tiff-jpeg');
		return decodeTiffJpeg(picture, picture.jpeg);
	}
	const data = decodeTiffStrips(picture);
	return picture.samples === 1 && picture.littleEndian === undefined
		? decodeIndexedTiff(picture, data)
		: decodeTiffSamples(picture, data);
}

export async function tiffPictureToPng(picture: TiffPicture): Promise<Uint8Array> {
	const { width, height, rgb, alpha } = await decodeTiffPicture(picture);
	return encodePng(width, height, rgb, alpha);
}
