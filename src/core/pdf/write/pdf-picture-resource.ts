import { decodeBase64 } from '../../digest';
import { decodeInspectedPng, jpegComponents } from '../../drawingml/raster-decode';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import type { PdfImageResource } from './pdf-vector';

const LARGE_PDF_PICTURES = { ...RASTER_IMAGE_LIMITS, maxPixels: 48_000_000 };

export function pdfPictureResource(
	bytes: Uint8Array,
	options: { allowLarge?: boolean; downsampled?: () => void } = {},
): PdfImageResource | undefined {
	if (bytes.byteLength > RASTER_IMAGE_LIMITS.maxImageBytes) return undefined;
	let info;
	try {
		info = inspectRasterImageStructure(
			bytes,
			options.allowLarge ? LARGE_PDF_PICTURES : RASTER_IMAGE_LIMITS,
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
	const large = info.pixelWidth * info.pixelHeight > RASTER_IMAGE_LIMITS.maxPixels;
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
