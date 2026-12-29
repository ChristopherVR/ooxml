/**
 * The resolution PowerPoint takes for a raster picture, which sizes it when it is inserted or
 * reset and sizes the tiles of a repeating picture. Measured on PowerPoint 16 (COM
 * `AddPicture`, `ScaleWidth(1, msoTrue)` and slide exports of generated files):
 *
 * - PNG: a `pHYs` chunk before the pixels, in metres. `eXIf` is ignored.
 * - BMP: the header's pixels per metre.
 * - JPEG: the JFIF density, then each Exif `XResolution`, `YResolution` and `ResolutionUnit`
 *   replaces the matching one of it (so Exif values without a unit keep JFIF's, and count for
 *   nothing without JFIF). A missing axis counts as 1. Without JFIF, Photoshop's resolution
 *   resource (`APP13` 8BIM 1005) is used when Exif says nothing.
 * - A missing unit or a zero on either axis: 96 by 96. GIF and everything else: 96.
 * - `a:blipFill/@dpi` changes nothing.
 *
 * @module drawingml/picture-density
 */
import { decodeBase64 } from '../digest/base64';
import { parseDataUrlHeader } from '../opc/safe-resource-url';
import { DEFAULT_PIXEL_DENSITY, rasterPixelDensity, type PixelDensity } from './raster-density';

export type { PixelDensity } from './raster-density';

/** PowerPoint's largest length (169,056 pt, 2^31 EMU) in pixels at 96 per inch. */
const MAX_NATURAL_PX = 225_408;
/** Metadata sits before the pixels; a data URL is decoded no further than this. */
const HEAD_BYTES = 512 * 1024;
const CM_PER_INCH = 2.54;
const MAX_PARTS = 256;
const MAX_REMEMBERED = 512;

interface Resolution {
	/** Pixels per unit is per inch (2.54 cm) when 1, per centimetre when 2.54, none when 0. */
	perInch: number;
	x: number;
	y: number;
}

interface Exif {
	x?: number;
	y?: number;
	unit?: number;
	orientation?: number;
}

function exif(view: DataView): Exif {
	const found: Exif = {};
	if (view.byteLength < 8) return found;
	const endian = view.getUint16(0);
	if (endian !== 0x4949 && endian !== 0x4d4d) return found;
	const little = endian === 0x4949;
	if (view.getUint16(2, little) !== 42) return found;
	const directory = view.getUint32(4, little);
	if (directory < 8 || directory > view.byteLength - 2) return found;
	const count = Math.min(view.getUint16(directory, little), MAX_PARTS);
	for (let index = 0; index < count; index++) {
		const at = directory + 2 + index * 12;
		if (at + 12 > view.byteLength) break;
		const tag = view.getUint16(at, little);
		const type = view.getUint16(at + 2, little);
		if (type === 3 && tag === 0x112) found.orientation = view.getUint16(at + 8, little);
		if (type === 3 && tag === 0x128) found.unit = view.getUint16(at + 8, little);
		if (type !== 5 || (tag !== 0x11a && tag !== 0x11b)) continue;
		const offset = view.getUint32(at + 8, little);
		if (offset + 8 > view.byteLength) continue;
		const denominator = view.getUint32(offset + 4, little);
		const value = denominator ? view.getUint32(offset, little) / denominator : 0;
		found[tag === 0x11a ? 'x' : 'y'] = value;
	}
	return found;
}

/** The resolution of Photoshop's image resource 1005, in pixels per inch. */
function photoshop(view: DataView): Resolution | undefined {
	for (let at = 14; at + 12 <= view.byteLength;) {
		if (view.getUint32(at) !== 0x3842494d) return undefined;
		const id = view.getUint16(at + 4);
		const name = view.getUint8(at + 6) + 1;
		const data = at + 6 + name + (name % 2);
		if (data + 4 > view.byteLength) return undefined;
		const size = view.getUint32(data);
		if (id === 0x3ed && size >= 16 && data + 20 <= view.byteLength) {
			return {
				perInch: 1,
				x: view.getUint32(data + 4) / 65536,
				y: view.getUint32(data + 12) / 65536,
			};
		}
		at = data + 4 + size + (size % 2);
	}
	return undefined;
}

function jpeg(view: DataView): { density?: PixelDensity; orientation?: number } {
	let jfif: Resolution | undefined;
	let resource: Resolution | undefined;
	let tags: Exif = {};
	for (let at = 2, part = 0; at + 4 <= view.byteLength && part < MAX_PARTS; part++) {
		const marker = view.getUint16(at);
		if (marker < 0xffc0 || marker === 0xffda) break;
		const length = view.getUint16(at + 2);
		const data = at + 4;
		const size = Math.min(length - 2, view.byteLength - data);
		const id = size >= 4 ? view.getUint32(data) : 0;
		const segment = () => new DataView(view.buffer, view.byteOffset + data, size);
		if (marker === 0xffe0 && id === 0x4a464946 && size >= 12) {
			const unit = view.getUint8(data + 7);
			jfif ??= {
				perInch: unit === 1 ? 1 : unit === 2 ? CM_PER_INCH : 0,
				x: view.getUint16(data + 8),
				y: view.getUint16(data + 10),
			};
		} else if (marker === 0xffe1 && id === 0x45786966 && size > 14) {
			tags = exif(new DataView(view.buffer, view.byteOffset + data + 6, size - 6));
		} else if (marker === 0xffed && id === 0x50686f74) {
			resource ??= photoshop(segment());
		}
		at += length + 2;
	}
	const stated = tags.x !== undefined || tags.y !== undefined || tags.unit !== undefined;
	const base = jfif ?? (stated ? undefined : resource) ?? { perInch: 0, x: 1, y: 1 };
	const perInch =
		tags.unit === undefined
			? base.perInch
			: tags.unit === 2
				? 1
				: tags.unit === 3
					? CM_PER_INCH
					: 0;
	const x = (tags.x ?? base.x) * perInch;
	const y = (tags.y ?? base.y) * perInch;
	return {
		...(x > 0 && y > 0 && { density: { x, y } }),
		...(tags.orientation !== undefined && { orientation: tags.orientation }),
	};
}

function bmp(view: DataView): PixelDensity | undefined {
	if (view.byteLength < 46 || view.getUint32(14, true) < 40) return undefined;
	const perInch = CM_PER_INCH / 100;
	const x = view.getInt32(38, true) * perInch;
	const y = view.getInt32(42, true) * perInch;
	return x > 0 && y > 0 ? { x, y } : undefined;
}

/**
 * The pixels to the inch PowerPoint takes for `bytes`, along the axes as a browser shows the
 * picture (a JPEG that Exif turns on its side has them swapped).
 */
export function readPictureDensity(bytes: Uint8Array): PixelDensity {
	if (bytes.length < 16) return DEFAULT_PIXEL_DENSITY;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const start = view.getUint16(0);
	if (start === 0xffd8) {
		const { density = DEFAULT_PIXEL_DENSITY, orientation = 1 } = jpeg(view);
		return orientation >= 5 && orientation <= 8 ? { x: density.y, y: density.x } : density;
	}
	if (start === 0x424d) return bmp(view) ?? DEFAULT_PIXEL_DENSITY;
	return rasterPixelDensity(bytes) ?? DEFAULT_PIXEL_DENSITY;
}

/** Densities other than 96 of pictures whose URL does not hold their bytes (`blob:`). */
const remembered = new Map<string, PixelDensity>();

/** Keep `density` as that of the picture `url` shows, for {@link pictureUrlDensity}. */
export function keepPictureDensity(url: string, density: PixelDensity): void {
	remembered.delete(url);
	if (density.x === 96 && density.y === 96) return;
	if (remembered.size >= MAX_REMEMBERED) remembered.delete(remembered.keys().next().value!);
	remembered.set(url, density);
}

/** Read and keep the density of the picture whose bytes `url` shows. */
export function rememberPictureDensity(url: string, bytes: Uint8Array): void {
	keepPictureDensity(url, readPictureDensity(bytes));
}

/** The density of the picture at `url`: as kept, else read from a data URL; else 96. */
export function pictureUrlDensity(url: string | undefined): PixelDensity {
	if (!url) return DEFAULT_PIXEL_DENSITY;
	const known = remembered.get(url);
	if (known) return known;
	const header = parseDataUrlHeader(url);
	if (!header?.base64 || !/^image\/(?:png|jpe?g|bmp)$/u.test(header.mime))
		return DEFAULT_PIXEL_DENSITY;
	const start = url.indexOf(',') + 1;
	const bytes = decodeBase64(url.slice(start, start + (HEAD_BYTES / 3) * 4));
	return bytes ? readPictureDensity(bytes) : DEFAULT_PIXEL_DENSITY;
}

/** The size in pixels at 96 per inch of a picture of `pixels`, as PowerPoint inserts it. */
export function naturalSizeAtDensity(
	pixels: { width: number; height: number },
	density: PixelDensity,
): { width: number; height: number } {
	const side = (length: number, perInch: number) =>
		Math.min(MAX_NATURAL_PX, (length * 96) / perInch);
	return { width: side(pixels.width, density.x), height: side(pixels.height, density.y) };
}
