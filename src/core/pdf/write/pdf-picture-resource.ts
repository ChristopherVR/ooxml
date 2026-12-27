import { decodeBase64 } from '../../digest';
import { decodeInspectedPng } from '../../drawingml/raster-decode';
import { jpegComponents } from '../../drawingml/jpeg-components';
import type { opaquePngStream } from '../../drawingml/png-stream';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { parseDataUrlHeader } from '../../opc/safe-resource-url';
import type { PdfImageResource } from './pdf-vector';

/** Word-style "Optimize for" PDF export settings for pictures (#503). */
export interface PdfOptimizeOptions {
	/** `'standard'` (default) uses the regular export sampling; `'minimumSize'` also uses `targetPpi` and `jpegQuality`. */
	optimizeFor?: 'standard' | 'minimumSize';
	/** Target resolution in ppi when `optimizeFor` is `'minimumSize'` (default `150`). */
	targetPpi?: number;
	/** JPEG quality in `0.1..1` when `optimizeFor` is `'minimumSize'` (default `0.78`). */
	jpegQuality?: number;
	/** JPEG encoder for hosts where `jpeg-js` cannot run (a browser): 8-bit RGB in, JPEG bytes out. */
	encodeJpeg?: (
		width: number,
		height: number,
		rgb: Uint8Array,
		quality: number,
	) => Promise<Uint8Array>;
}

const LARGE_PDF_PICTURES = { ...RASTER_IMAGE_LIMITS, maxPixels: 48_000_000 };

function jpegHasAdobeCmykTransform(bytes: Uint8Array): boolean {
	let at = 2;
	while (at + 4 <= bytes.length) {
		if (bytes[at] !== 0xff) return false;
		while (at < bytes.length && bytes[at] === 0xff) at++;
		if (at >= bytes.length) return false;
		const marker = bytes[at++]!;
		if (marker === 0xda || marker === 0xd9) return false;
		if (marker >= 0xd0 && marker <= 0xd8) continue;
		if (at + 2 > bytes.length) return false;
		const length = (bytes[at]! << 8) | bytes[at + 1]!;
		if (length < 2 || at + length > bytes.length) return false;
		if (
			marker === 0xee &&
			length >= 14 &&
			bytes[at + 2] === 0x41 &&
			bytes[at + 3] === 0x64 &&
			bytes[at + 4] === 0x6f &&
			bytes[at + 5] === 0x62 &&
			bytes[at + 6] === 0x65
		) {
			const transform = bytes[at + 13]!;
			return transform === 0 || transform === 2;
		}
		at += length;
	}
	return false;
}

export function pdfPictureResource(
	bytes: Uint8Array,
	options: {
		allowLarge?: boolean;
		allowInterlacedPng?: boolean;
		downsampled?: () => void;
		opaquePng?: typeof opaquePngStream;
	} = {},
): PdfImageResource | undefined {
	if (bytes.byteLength > RASTER_IMAGE_LIMITS.maxImageBytes) return undefined;
	let info;
	try {
		info = inspectRasterImageStructure(
			bytes,
			options.allowLarge ? LARGE_PDF_PICTURES : RASTER_IMAGE_LIMITS,
			{ allowPngMetadataErrors: true },
		);
	} catch {
		return undefined;
	}
	if (info.mimeType === 'image/jpeg') {
		const components = jpegComponents(bytes);
		if (components === 1 || components === 3 || components === 4)
			return {
				width: info.pixelWidth,
				height: info.pixelHeight,
				data: bytes,
				filter: 'DCTDecode',
				...(components === 1
					? { colorSpace: 'DeviceGray' as const }
					: components === 4
						? {
								colorSpace: 'DeviceCMYK' as const,
								...(jpegHasAdobeCmykTransform(bytes)
									? { decode: [1, 0, 1, 0, 1, 0, 1, 0] as const }
									: {}),
							}
						: {}),
			};
	}
	if (options.allowInterlacedPng === false && info.mimeType === 'image/png' && bytes[28] === 1)
		return undefined;
	const large = info.pixelWidth * info.pixelHeight > RASTER_IMAGE_LIMITS.maxPixels;
	const compressed = !large ? options.opaquePng?.(bytes, info) : undefined;
	if (compressed)
		return {
			width: info.pixelWidth,
			height: info.pixelHeight,
			data: compressed.data,
			filter: 'FlateDecode',
			pngPredictor: compressed.channels,
			bitsPerComponent: compressed.bitsPerComponent,
			...(compressed.palette
				? { palette: compressed.palette }
				: compressed.channels === 1
					? { colorSpace: 'DeviceGray' }
					: {}),
		};
	const png = decodeInspectedPng(bytes, info, large ? 8_000_000 : Infinity);
	if (png) {
		if (large) options.downsampled?.();
		return {
			width: png.width,
			height: png.height,
			data: png.rgb,
			...(png.alpha && { alpha: { data: png.alpha } }),
		};
	}
	return undefined;
}

/** Convert a decoded raster to PDF colour samples and an optional soft mask. */
export function pdfRgbaPicture(picture: {
	width: number;
	height: number;
	rgba: Uint8Array | Uint8ClampedArray;
}): PdfImageResource | undefined {
	const { width, height, rgba } = picture;
	if (
		!Number.isSafeInteger(width) ||
		!Number.isSafeInteger(height) ||
		width <= 0 ||
		height <= 0 ||
		width > RASTER_IMAGE_LIMITS.maxDimension ||
		height > RASTER_IMAGE_LIMITS.maxDimension ||
		width * height > RASTER_IMAGE_LIMITS.maxPixels ||
		rgba.length !== width * height * 4
	)
		return undefined;
	const rgb = new Uint8Array(width * height * 3);
	const alpha = new Uint8Array(width * height);
	let translucent = false;
	for (let pixel = 0; pixel < width * height; pixel++) {
		rgb[pixel * 3] = rgba[pixel * 4]!;
		rgb[pixel * 3 + 1] = rgba[pixel * 4 + 1]!;
		rgb[pixel * 3 + 2] = rgba[pixel * 4 + 2]!;
		alpha[pixel] = rgba[pixel * 4 + 3]!;
		if (alpha[pixel] !== 255) translucent = true;
	}
	return { width, height, data: rgb, ...(translucent ? { alpha: { data: alpha } } : {}) };
}

/** Only embedded raster data is read. External URLs are left to the host. */
export function pdfDataPictureResource(url: string): PdfImageResource | undefined {
	if (url.length > 12 * 1024 * 1024) return undefined;
	const header = parseDataUrlHeader(url);
	if (!header?.base64 || !/^image\/(?:png|jpe?g)$/u.test(header.mime)) return undefined;
	try {
		const bytes = decodeBase64(url.slice(url.indexOf(',') + 1));
		return bytes && pdfPictureResource(bytes);
	} catch {
		return undefined;
	}
}

/**
 * Downsamples and recompresses a PDF image resource for `optimizeFor: 'minimumSize'` (#503).
 * Never upscales; preserves alpha transparency; valid for PDF/A (JPEG DCTDecode is allowed).
 */
export async function optimizePdfPicture(
	resource: PdfImageResource,
	drawnWidthPx: number,
	drawnHeightPx: number,
	options: PdfOptimizeOptions,
): Promise<{ resource: PdfImageResource; downsampled: boolean }> {
	if (options.optimizeFor !== 'minimumSize') return { resource, downsampled: false };
	const { shrinkPdfPicture } = await import('./pdf-picture-shrink');
	return shrinkPdfPicture(resource, drawnWidthPx, drawnHeightPx, options);
}
