import { checkImageDimensions, RasterImageError, type ImageLimits } from './raster-image';
import type { DecodedRaster } from './raster-decode';
import { encodePng } from './raster-encode';
import { readTiffSegment, type TiffFaxOptions } from './tiff-compression';

const TAG_SIZES = [0, 1, 1, 2, 4, 8, 1, 1, 2, 4, 8, 4, 8, 4] as const;
const TIFF_TAGS = new Set([
	256, 257, 258, 259, 262, 266, 273, 274, 277, 278, 279, 284, 292, 293, 317, 320, 322, 323, 324,
	325, 338, 339,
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

function readTags(view: DataView, firstImageOnly: boolean): Map<number, number[]> {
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
	for (let at = offset + 2; at < end; at += 12) {
		const tag = word(at);
		const type = word(at + 2);
		const size = TAG_SIZES[type];
		const items = long(at + 4);
		const length = (size ?? 0) * items;
		const start = length > 4 ? long(at + 8) : at + 8;
		if (!size || !items || start < 8 || length > view.byteLength - start)
			invalid('Invalid TIFF directory field range.');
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
	return tags;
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
	compression: number;
}

/** Validate a strip or tile TIFF image and its compressed data before decoding pixels. */
export function inspectTiff(
	view: DataView,
	limits: ImageLimits,
	{ firstImageOnly = false }: { firstImageOnly?: boolean } = {},
): TiffPicture {
	const tags = readTags(view, firstImageOnly);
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
	const sampleFormat = tags.get(339) ?? [1];
	const supportedColor =
		((photometric === 0 || photometric === 1) && samples === 1 && [1, 2, 4, 8].includes(depth)) ||
		(photometric === 2 &&
			depth === 8 &&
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
		single(284, 1) !== 1 ||
		(fillOrder !== 1 && !(faxCompression && fillOrder === 2)) ||
		single(274, 1) !== 1 ||
		(!faxCompression && ![1, 5, 8, 32773, 32946].includes(compression)) ||
		(faxCompression &&
			(depth !== 1 ||
				![0, 1].includes(photometric) ||
				(compression === 3 ? ![0, 1, 4, 5].includes(faxFlags) : faxFlags !== 0))) ||
		(predictor !== 1 && (predictor !== 2 || depth !== 8))
	)
		unsupported();
	const tiled = [322, 323, 324, 325].some((tag) => tags.has(tag));
	const offsets = tags.get(tiled ? 324 : 273) ?? [];
	const sizes = tags.get(tiled ? 325 : 279) ?? [];
	const rows = single(278, pixelHeight);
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
		tiles = { across, rows: tileHeight, stride: (tileWidth * samples * depth) / 8 };
	}
	const expected = tiles
		? tiles.across * Math.ceil(pixelHeight / tiles.rows)
		: Math.ceil(pixelHeight / rows);
	if (!rows || offsets.length !== expected || offsets.length !== sizes.length)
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
			: stride * Math.min(rows, pixelHeight - i * rows);
		readTiffSegment(encoded, decodedSize, compression, fax);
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
		compression,
	};
}

/** Decode validated strips into the packed samples of the first image. */
function decodeTiffStrips(picture: TiffPicture): Uint8Array {
	const { pixelHeight: height, stride, samples, tiles } = picture;
	const data = new Uint8Array(stride * height);
	let at = 0;
	for (const [index, { encoded, decodedSize }] of picture.strips.entries()) {
		const output = tiles ? new Uint8Array(decodedSize) : data.subarray(at, at + decodedSize);
		readTiffSegment(encoded, decodedSize, picture.compression, picture.fax, output);
		const pitch = tiles?.stride ?? stride;
		if (picture.predictor === 2)
			for (let row = 0; row < output.length; row += pitch)
				for (let i = row + samples; i < row + pitch; i++)
					output[i] = output[i]! + output[i - samples]!;
		if (tiles) {
			const left = (index % tiles.across) * pitch;
			const top = Math.floor(index / tiles.across) * tiles.rows;
			const columns = Math.min(pitch, stride - left);
			for (let y = 0; y < Math.min(tiles.rows, height - top); y++)
				data.set(output.subarray(y * pitch, y * pitch + columns), (top + y) * stride + left);
		}
		at += decodedSize;
	}
	return data;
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
	const data = decodeTiffStrips(picture);
	if (picture.samples === 1) return decodeIndexedTiff(picture, data);
	const imported = await import('utif').catch(() => {
		throw new RasterImageError('unsupported-image', 'The TIFF preview decoder is unavailable.');
	});
	const decoder = ('default' in imported ? imported.default : imported) as typeof import('utif');
	const { pixelWidth: width, pixelHeight: height, samples } = picture;
	const rgba = decoder.toRGBA8({
		width,
		height,
		data,
		t258: picture.bits,
		t262: [picture.photometric],
		t320: picture.palette,
	});
	const rgb = new Uint8Array(width * height * 3);
	const alpha = samples === 4 ? new Uint8Array(width * height) : undefined;
	for (let i = 0; i < width * height; i++) {
		const a = rgba[i * 4 + 3]!;
		const factor = picture.alpha === 1 && a > 0 ? 255 / a : 1;
		for (let channel = 0; channel < 3; channel++)
			rgb[i * 3 + channel] = Math.min(255, Math.round(rgba[i * 4 + channel]! * factor));
		if (alpha) alpha[i] = a;
	}
	return { width, height, rgb, ...(alpha ? { alpha } : {}) };
}

export async function tiffPictureToPng(picture: TiffPicture): Promise<Uint8Array> {
	const { width, height, rgb, alpha } = await decodeTiffPicture(picture);
	return encodePng(width, height, rgb, alpha);
}
