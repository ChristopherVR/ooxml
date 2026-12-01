import { decodeBase64 } from '../../digest';
import { decodeInspectedPng, jpegComponents } from '../../drawingml/raster-decode';
import type { opaquePngStream } from '../../drawingml/png-stream';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import type { PdfImageResource } from './pdf-vector';

/** Word-style "Optimize for" PDF export settings for pictures (#503). */
export interface PdfOptimizeOptions {
	/** `'standard'` (default) keeps original resolution; `'minimumSize'` downsamples and recompresses pictures to drawn resolution. */
	optimizeFor?: 'standard' | 'minimumSize';
	/** Target resolution in ppi when `optimizeFor` is `'minimumSize'` (default `150`). */
	targetPpi?: number;
	/** JPEG quality in `0.1..1` when `optimizeFor` is `'minimumSize'` (default `0.78`). */
	jpegQuality?: number;
}

const LARGE_PDF_PICTURES = { ...RASTER_IMAGE_LIMITS, maxPixels: 48_000_000 };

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
		if (components === 1 || components === 3)
			return {
				width: info.pixelWidth,
				height: info.pixelHeight,
				data: bytes,
				filter: 'DCTDecode',
				...(components === 1 && { colorSpace: 'DeviceGray' }),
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

/** Only embedded raster data is read. External URLs are left to the host. */
export function pdfDataPictureResource(url: string): PdfImageResource | undefined {
	const prefix = /^data:image\/(?:png|jpe?g);base64,/i.exec(url);
	if (!prefix || url.length > 12 * 1024 * 1024) return undefined;
	try {
		const bytes = decodeBase64(url.slice(prefix[0].length));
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
	const targetPpi = options.targetPpi ?? 150;
	const jpegQuality = options.jpegQuality ?? 0.78;
	const maxWidthPx =
		drawnWidthPx > 0 ? Math.max(1, Math.round((drawnWidthPx / 96) * targetPpi)) : resource.width;
	const maxHeightPx =
		drawnHeightPx > 0 ? Math.max(1, Math.round((drawnHeightPx / 96) * targetPpi)) : resource.height;
	const needsResize = resource.width > maxWidthPx || resource.height > maxHeightPx;
	if (!needsResize && resource.filter === 'DCTDecode') {
		return { resource, downsampled: false };
	}

	let decoded: { width: number; height: number; rgb: Uint8Array; alpha?: Uint8Array } | undefined;
	if (resource.filter === 'DCTDecode') {
		try {
			const { decodeInspectedJpeg } = await import('../../drawingml/jpeg-raster');
			decoded = await decodeInspectedJpeg(resource.data, {
				pixelWidth: resource.width,
				pixelHeight: resource.height,
			});
		} catch {
			return { resource, downsampled: false };
		}
	} else if (!resource.filter && resource.data.length === resource.width * resource.height * 3) {
		decoded = {
			width: resource.width,
			height: resource.height,
			rgb: resource.data,
			...(resource.alpha && !resource.alpha.filter ? { alpha: resource.alpha.data } : {}),
		};
	}
	if (!decoded) return { resource, downsampled: false };

	const { encodeJpeg, hasTransparency, resampleRaster } =
		await import('../../drawingml/raster-resample');
	const { raster } = resampleRaster(decoded, maxWidthPx, maxHeightPx);
	const resized = raster.width < resource.width || raster.height < resource.height;
	if (hasTransparency(raster.alpha)) {
		if (!resized) return { resource, downsampled: false };
		return {
			resource: {
				width: raster.width,
				height: raster.height,
				data: raster.rgb,
				...(raster.alpha ? { alpha: { data: raster.alpha } } : {}),
			},
			downsampled: true,
		};
	}

	const jpeg = await encodeJpeg(raster.width, raster.height, raster.rgb, jpegQuality);
	if (!resized && resource.filter === 'DCTDecode' && jpeg.byteLength >= resource.data.byteLength) {
		return { resource, downsampled: false };
	}
	return {
		resource: {
			width: raster.width,
			height: raster.height,
			data: jpeg,
			filter: 'DCTDecode',
		},
		downsampled: true,
	};
}
