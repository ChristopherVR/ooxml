import { NS } from '../xml/index';
import { VisioPackage, VisioPackageError } from './package';
import { children, type Report } from './sheet';
import { inspectPicture, inspectPictureInput, type VisioPictureInfo } from './picture-inspection';
import { svgPictureBytes } from '../drawingml/static-svg-picture';
import { svgRelationshipId } from './svg-original';
import type { VisioImage } from './model';
import { keptPicture, pictureMemory, VISIO_PICTURE_TIME } from './picture-memory';

export type { VisioPictureInfo } from './picture-inspection';

export type {
	RasterImageOptions as VisioImageOptions,
	RasterImageInfo as VisioRasterImageInfo,
} from '../drawingml/raster-image';
import {
	inspectRasterImage,
	RasterImageError,
	RASTER_IMAGE_LIMITS,
	type RasterImageOptions as VisioImageOptions,
	type RasterImageInfo as VisioRasterImageInfo,
	type RasterImageErrorCode as VisioImageErrorCode,
} from '../drawingml/raster-image';
export type { RasterImageErrorCode as VisioImageErrorCode } from '../drawingml/raster-image';
type ImageLimits = Required<VisioImageOptions>;
const IMAGE = `${NS.r}/image`;
export const VISIO_RASTER_IMAGE_LIMITS = RASTER_IMAGE_LIMITS;
/**
 * Sixteen million pixels, the raster limit, take 64 MB in the uncompressed bitmaps Visio stores. A
 * package part may take 16 MiB unless the caller raises `maxEntryBytes`.
 */
export const VISIO_BITMAP_MAX_BYTES = 64 * 1024 * 1024;
export class VisioImageError extends Error {
	constructor(
		public readonly code: VisioImageErrorCode,
		message: string,
	) {
		super(message);
		this.name = 'VisioImageError';
	}
}
export function inspectVisioRasterImage(
	bytes: Uint8Array,
	options: VisioImageOptions = {},
): VisioRasterImageInfo {
	try {
		return inspectRasterImage(bytes, options);
	} catch (error) {
		if (error instanceof RasterImageError) throw new VisioImageError(error.code, error.message);
		throw error;
	}
}

/** Inspect a local picture by bytes, before constructing an insert command. */
export function inspectVisioPicture(bytes: Uint8Array): VisioPictureInfo {
	try {
		const { mimeType, pixelWidth, pixelHeight, ...info } = inspectPictureInput(bytes);
		const decode = 'decode' in info && info.decode;
		const inches = 'inches' in info ? info.inches : undefined;
		return {
			mimeType,
			pixelWidth,
			pixelHeight,
			...(decode && { decode }),
			...(inches && { inches }),
		};
	} catch (error) {
		if (error instanceof RasterImageError) throw new VisioImageError(error.code, error.message);
		throw error;
	}
}

/** Read only authenticated internal image parts; no URLs or active media are returned. */
export async function readVisioImage(
	pkg: VisioPackage,
	sourcePart: string,
	foreignData: Element,
	report: Report,
	options: VisioImageOptions = {},
): Promise<VisioImage | undefined> {
	const limits: ImageLimits = {
		...VISIO_RASTER_IMAGE_LIMITS,
		...options,
	};
	if (Object.values(limits).some((value) => !Number.isSafeInteger(value) || value <= 0))
		throw new VisioPackageError('INVALID_LIMIT', 'Image limits must be positive safe integers.');
	const omit = (code: string, message: string) => {
		report(code, message, { part: sourcePart });
		return undefined;
	};
	if (
		foreignData.getAttribute('ForeignType') &&
		foreignData.getAttribute('ForeignType') !== 'Bitmap'
	)
		return omit('unsupported-image', 'Only embedded bitmap foreign data is supported.');
	const refs = children(foreignData, 'Rel');
	const id = refs.length === 1 ? refs[0]?.getAttributeNS(NS.r, 'id') : undefined;
	const rel = id ? (await pkg.relationships(sourcePart)).get(id) : undefined;
	if (!rel)
		return omit('invalid-image-relationship', 'Image has no unambiguous relationship reference.');
	if (rel.mode !== 'Internal')
		return omit('external-image', 'External image relationships are not loaded.');
	if (rel.type !== IMAGE)
		return omit(
			'invalid-image-relationship',
			'Foreign data does not reference an image relationship.',
		);
	const svg = (await pkg.relationships(sourcePart)).get(svgRelationshipId(id!));
	if (svg?.mode === 'Internal' && svg.type === IMAGE && /\.svg$/i.test(svg.target)) {
		// The PNG stands in for an original that is not static artwork.
		const image = await readVisioImagePart(pkg, svg.target, () => {}, options, sourcePart);
		if (image?.mimeType === 'image/svg+xml') return { ...image, sourceMimeType: 'image/png' };
		report(
			'picture-original-ignored',
			'The SVG kept beside a picture cannot be drawn here; the picture itself is shown.',
			{ part: sourcePart },
		);
	}
	return readVisioImagePart(pkg, rel.target, report, options, sourcePart);
}

/**
 * Read and validate one internal bitmap part by name: a picture, or the stored preview of an
 * embedded OLE object. Metafiles are not bitmaps and are refused here.
 */
export async function readVisioImagePart(
	pkg: VisioPackage,
	target: string,
	report: Report,
	options: VisioImageOptions = {},
	sourcePart = target,
): Promise<VisioImage | undefined> {
	const limits: ImageLimits = { ...VISIO_RASTER_IMAGE_LIMITS, ...options };
	if (Object.values(limits).some((value) => !Number.isSafeInteger(value) || value <= 0))
		throw new VisioPackageError('INVALID_LIMIT', 'Image limits must be positive safe integers.');
	const omit = (code: string, message: string) => {
		report(code, message, { part: sourcePart });
		return undefined;
	};
	// Uncompressed bitmaps are kept as PNG, so only that has to fit the limit.
	const maxBytes =
		options.maxImageBytes === undefined && target.toLowerCase().endsWith('.bmp')
			? VISIO_BITMAP_MAX_BYTES
			: limits.maxImageBytes;
	if (pkg.getPartByteLength(target) > maxBytes)
		return omit('image-limit', 'Raster image bytes exceed the configured limit before inflation.');
	const bytes = await pkg.readBytes(target);
	if (bytes.length > maxBytes)
		return omit('image-limit', 'Raster image bytes exceed the configured limit.');
	let cache = validationCache.get(pkg);
	if (!cache) {
		cache = { assets: new Map(), decodedPixels: 0, previewBytes: 0 };
		validationCache.set(pkg, cache);
	}
	const key = `${target}\0${limits.maxImageBytes}/${limits.maxPixels}/${limits.maxDimension}`;
	let pending = cache.assets.get(key);
	if (!pending) {
		pending = prepareImage(pkg, bytes, limits, cache, target, report);
		cache.assets.set(key, pending);
	}
	try {
		return await pending;
	} catch (error) {
		if (error instanceof RasterImageError) return omit(error.code, error.message);
		throw error;
	}
}

/** A stored bitmap as a PNG, unless it cannot be read or the time for bitmaps is used up. */
async function bitmapPicture(pkg: VisioPackage, bytes: Uint8Array) {
	const clock = pictureMemory(pkg);
	if (clock.bitmapMs >= VISIO_PICTURE_TIME.bitmapMs) return undefined;
	// The converter loads with the first bitmap; a drawing without one never downloads it.
	const { visioBitmapToPng } = await import('./bitmap-picture');
	const started = Date.now();
	const png = visioBitmapToPng(bytes);
	const elapsed = Date.now() - started;
	clock.bitmapMs += elapsed;
	clock.ms += elapsed;
	return png;
}

interface ImageCache {
	assets: Map<string, Promise<VisioImage>>;
	decodedPixels: number;
	previewBytes: number;
}
// Package-keyed cache is weak, so finished imports do not retain package buffers.
const validationCache = new WeakMap<VisioPackage, ImageCache>();

async function prepareImage(
	pkg: VisioPackage,
	bytes: Uint8Array,
	limits: ImageLimits,
	cache: ImageCache,
	target: string,
	report: Report,
): Promise<VisioImage> {
	if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
		const png = await keptPicture(pkg, 'bitmap', target, () => bitmapPicture(pkg, bytes));
		if (!png && pictureMemory(pkg).bitmapMs >= VISIO_PICTURE_TIME.bitmapMs)
			report(
				'bitmap-not-converted',
				'The bitmaps of this drawing take long to convert; this one is shown as it is stored, without transparency.',
				{ part: target },
			);
		if (
			png &&
			png.bytes.length <= limits.maxImageBytes &&
			png.pixelWidth * png.pixelHeight <= limits.maxPixels &&
			Math.max(png.pixelWidth, png.pixelHeight) <= limits.maxDimension
		)
			return { ...png, sourceMimeType: 'image/bmp' };
		if (bytes.length > limits.maxImageBytes)
			throw new RasterImageError('image-limit', 'Raster image bytes exceed the configured limit.');
	}
	const info = inspectPicture(bytes, limits, false);
	const { pixelWidth, pixelHeight } = info;
	if (info.mimeType === 'image/svg+xml') {
		if (!target.toLowerCase().endsWith('.svg'))
			throw new RasterImageError('unsupported-image', 'SVG requires an SVG image part.');
		return { mimeType: info.mimeType, pixelWidth, pixelHeight, bytes: svgPictureBytes(info.svg) };
	}
	if (info.mimeType === 'image/tiff' || ('decode' in info && info.decode)) {
		cache.decodedPixels += pixelWidth * pixelHeight;
		if (cache.decodedPixels > 32_000_000)
			throw new RasterImageError(
				'image-limit',
				'Document TIFF and BMP previews exceed the decoded pixel limit.',
			);
		// The decoder loads with the first such picture; a drawing without one never downloads it.
		const { decodedPicture } = await import('./picture-decode');
		const { mimeType, bytes: preview } = await decodedPicture(bytes, limits);
		cache.previewBytes += preview.length;
		if (
			preview.length > VISIO_RASTER_IMAGE_LIMITS.maxImageBytes ||
			cache.previewBytes > 32 * 1024 * 1024
		)
			throw new RasterImageError('image-limit', 'Decoded previews exceed the PNG byte limit.');
		return {
			mimeType,
			sourceMimeType: info.mimeType === 'image/tiff' ? 'image/tiff' : 'image/bmp',
			pixelWidth,
			pixelHeight,
			bytes: preview,
		};
	}
	if (info.mimeType === 'image/x-emf')
		throw new RasterImageError('unsupported-image', 'Expected a bitmap.');
	return { mimeType: info.mimeType, pixelWidth, pixelHeight, bytes };
}
