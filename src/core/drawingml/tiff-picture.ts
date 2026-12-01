import { checkImageDimensions, RasterImageError, type ImageLimits } from './raster-image';
import type { DecodedRaster } from './raster-decode';
import { encodePng } from './raster-encode';
import { readTiffSegment, undoTiffPredictor, type TiffFaxOptions } from './tiff-compression';
import type { TiffJpeg, TiffOjpegTables } from './tiff-jpeg';

const TAG_SIZES = [0, 1, 1, 2, 4, 8, 1, 1, 2, 4, 8, 4, 8, 4] as const;
const TIFF_TAGS = new Set([
	256, 257, 258, 259, 262, 266, 273, 274, 277, 278, 279, 284, 292, 293, 317, 320, 322, 323, 324,
	325, 338, 339, 513, 514, 515, 519, 520, 521, 530,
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
	orientation?: number;
	compression: number;
}

function readOjpegTables(
	view: DataView,
	tags: Map<number, number[]>,
	samples: number,
	photometric: number,
): TiffOjpegTables {
	const qOffsets = tags.get(519);
	const dcOffsets = tags.get(520);
	const acOffsets = tags.get(521);
	if (
		!qOffsets ||
		!dcOffsets ||
		!acOffsets ||
		qOffsets.length !== samples ||
		dcOffsets.length !== samples ||
		acOffsets.length !== samples
	)
		return unsupported();
	const qTables = qOffsets.map((offset) => {
		if (offset < 8 || offset + 64 > view.byteLength) invalid('Invalid TIFF OJPEG Q-table range.');
		return new Uint8Array(view.buffer, view.byteOffset + offset, 64);
	});
	const readHuffman = (offset: number) => {
		if (offset < 8 || offset + 16 > view.byteLength)
			invalid('Invalid TIFF OJPEG Huffman table range.');
		let symbols = 0;
		for (let i = 0; i < 16; i++) symbols += view.getUint8(offset + i);
		if (symbols > 256 || offset + 16 + symbols > view.byteLength)
			invalid('Invalid TIFF OJPEG Huffman table length.');
		return new Uint8Array(view.buffer, view.byteOffset + offset, 16 + symbols);
	};
	const dcTables = dcOffsets.map(readHuffman);
	const acTables = acOffsets.map(readHuffman);
	const restartEntry = tags.get(515);
	const restartInterval = restartEntry?.length === 1 ? restartEntry[0]! : 0;
	const subEntry = tags.get(530);
	const subsampling: readonly [number, number] =
		photometric === 6 ? (subEntry?.length === 2 ? [subEntry[0]!, subEntry[1]!] : [2, 2]) : [1, 1];
	if (
		subsampling[0] < 1 ||
		subsampling[0] > 4 ||
		subsampling[1] < 1 ||
		subsampling[1] > 4 ||
		restartInterval > 0xffff
	)
		invalid('Invalid TIFF OJPEG parameters.');
	return { qTables, dcTables, acTables, restartInterval, subsampling };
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
	const orientation = single(274, 1);
	const supportedColor = jpeg
		? depth === 8 &&
			predictor === 1 &&
			((photometric === 1 && samples === 1) || ([2, 6].includes(photometric) && samples === 3))
		: ((photometric === 0 || photometric === 1) &&
				((samples === 1 && [1, 2, 4, 8, 16].includes(depth)) ||
					(samples === 2 && [1, 2].includes(alpha) && (depth === 8 || depth === 16)))) ||
			(photometric === 2 &&
				(depth === 8 || depth === 16) &&
				(samples === 3 || (samples === 4 && [1, 2].includes(alpha)))) ||
			(photometric === 5 && samples === 4 && (depth === 8 || depth === 16)) ||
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
		orientation < 1 ||
		orientation > 8 ||
		(!jpeg && !faxCompression && ![1, 5, 8, 32773, 32946].includes(compression)) ||
		(faxCompression &&
			(depth !== 1 ||
				![0, 1].includes(photometric) ||
				(compression === 3 ? ![0, 1, 4, 5].includes(faxFlags) : faxFlags !== 0))) ||
		(predictor !== 1 && (predictor !== 2 || (depth !== 8 && depth !== 16)))
	)
		unsupported();
	const tiled = [322, 323, 324, 325].some((tag) => tags.has(tag));
	if (oldJpeg && tiled) unsupported();
	const ojpegInterchange = oldJpeg && tags.has(513);
	const ojpegTables =
		oldJpeg && !ojpegInterchange ? readOjpegTables(view, tags, samples, photometric) : undefined;
	const offsets = tags.get(ojpegInterchange ? 513 : tiled ? 324 : 273) ?? [];
	const sizes = tags.get(ojpegInterchange ? 514 : tiled ? 325 : 279) ?? [];
	const rows = ojpegInterchange ? pixelHeight : single(278, pixelHeight);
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
		...(orientation !== 1 ? { orientation } : {}),
		...(jpeg
			? {
					jpeg: {
						tables: oldJpeg ? undefined : jpegTables,
						...(ojpegTables ? { ojpeg: ojpegTables } : {}),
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
	const hasAlpha =
		(photometric === 2 && samples === 4) ||
		((photometric === 0 || photometric === 1) && samples === 2);
	const alpha = hasAlpha ? new Uint8Array(pixels) : undefined;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const wide = littleEndian !== undefined;
	const max = wide ? 65535 : 255;
	const read = wide ? (i: number) => view.getUint16(i * 2, littleEndian) : (i: number) => data[i]!;
	for (let pixel = 0; pixel < pixels; pixel++) {
		const at = pixel * samples;
		if (photometric === 5) {
			const c = read(at) / max;
			const m = read(at + 1) / max;
			const y = read(at + 2) / max;
			const k = read(at + 3) / max;
			const invK = 1 - k;
			rgb[pixel * 3] = Math.round(255 * (1 - c) * invK);
			rgb[pixel * 3 + 1] = Math.round(255 * (1 - m) * invK);
			rgb[pixel * 3 + 2] = Math.round(255 * (1 - y) * invK);
			continue;
		}
		const a = alpha ? read(at + samples - 1) : max;
		if (alpha) alpha[pixel] = Math.round((a * 255) / max);
		const scale = 255 / (picture.alpha === 1 && a > 0 ? a : max);
		for (let channel = 0; channel < 3; channel++) {
			const sample = read(at + (samples <= 2 ? 0 : channel));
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

function applyTiffOrientation(
	raster: DecodedRaster,
	orientation: number | undefined,
): DecodedRaster {
	if (!orientation || orientation === 1) return raster;
	const { width: w, height: h, rgb, alpha } = raster;
	const transposed = orientation >= 5;
	const outW = transposed ? h : w;
	const outH = transposed ? w : h;
	const outRgb = new Uint8Array(outW * outH * 3);
	const outAlpha = alpha ? new Uint8Array(outW * outH) : undefined;
	for (let y = 0; y < h; y++) {
		for (let x = 0; x < w; x++) {
			let dx = x;
			let dy = y;
			switch (orientation) {
				case 2:
					dx = w - 1 - x;
					break;
				case 3:
					dx = w - 1 - x;
					dy = h - 1 - y;
					break;
				case 4:
					dy = h - 1 - y;
					break;
				case 5:
					dx = y;
					dy = x;
					break;
				case 6:
					dx = h - 1 - y;
					dy = x;
					break;
				case 7:
					dx = h - 1 - y;
					dy = w - 1 - x;
					break;
				case 8:
					dx = y;
					dy = w - 1 - x;
					break;
			}
			const src = y * w + x;
			const dst = dy * outW + dx;
			outRgb[dst * 3] = rgb[src * 3]!;
			outRgb[dst * 3 + 1] = rgb[src * 3 + 1]!;
			outRgb[dst * 3 + 2] = rgb[src * 3 + 2]!;
			if (outAlpha && alpha) outAlpha[dst] = alpha[src]!;
		}
	}
	return { width: outW, height: outH, rgb: outRgb, ...(outAlpha ? { alpha: outAlpha } : {}) };
}

/** Convert validated TIFF samples to the RGB and alpha planes the exporters use. */
export async function decodeTiffPicture(picture: TiffPicture): Promise<DecodedRaster> {
	let raster: DecodedRaster;
	if (picture.jpeg) {
		const { decodeTiffJpeg } = await import('./tiff-jpeg');
		raster = await decodeTiffJpeg(picture, picture.jpeg);
	} else {
		const data = decodeTiffStrips(picture);
		raster =
			picture.samples === 1 && picture.littleEndian === undefined
				? decodeIndexedTiff(picture, data)
				: decodeTiffSamples(picture, data);
	}
	return applyTiffOrientation(raster, picture.orientation);
}

export async function tiffPictureToPng(picture: TiffPicture): Promise<Uint8Array> {
	const { width, height, rgb, alpha } = await decodeTiffPicture(picture);
	return encodePng(width, height, rgb, alpha);
}
