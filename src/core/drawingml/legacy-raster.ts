import type { DecodedRaster } from './raster-decode';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from './raster-image';

/** RGBA samples as colour samples, with an alpha plane only when a pixel is translucent. */
export function rasterOfRgba(
	width: number,
	height: number,
	rgba: ArrayLike<number>,
): DecodedRaster {
	const pixels = width * height;
	const rgb = new Uint8Array(pixels * 3);
	const alpha = new Uint8Array(pixels);
	let translucent = false;
	for (let pixel = 0; pixel < pixels; pixel++) {
		rgb[pixel * 3] = rgba[pixel * 4]!;
		rgb[pixel * 3 + 1] = rgba[pixel * 4 + 1]!;
		rgb[pixel * 3 + 2] = rgba[pixel * 4 + 2]!;
		alpha[pixel] = rgba[pixel * 4 + 3]!;
		if (alpha[pixel] !== 255) translucent = true;
	}
	return { width, height, rgb, ...(translucent && { alpha }) };
}

/**
 * The pixels of a BMP, a TIFF (its first image) or a GIF (its first frame), without a canvas.
 * `undefined` for any other format and for a picture that is damaged, unsupported or over the
 * raster limits. Each decoder is loaded with the first picture that needs it.
 */
export async function decodeLegacyRaster(bytes: Uint8Array): Promise<DecodedRaster | undefined> {
	if (bytes.byteLength > RASTER_IMAGE_LIMITS.maxImageBytes) return undefined;
	try {
		if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
			const { decodeBmp } = await import('./bmp-inspection');
			return decodeBmp(bytes, RASTER_IMAGE_LIMITS);
		}
		if (bytes[0] === bytes[1] && (bytes[0] === 0x49 || bytes[0] === 0x4d)) {
			const [{ hasTiffSignature, inspectTiff }, { decodeTiffPicture }] = await Promise.all([
				import('./tiff-picture'),
				import('./tiff-decode'),
			]);
			const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
			if (!hasTiffSignature(view)) return undefined;
			const picture = inspectTiff(view, RASTER_IMAGE_LIMITS, { firstImageOnly: true });
			return await decodeTiffPicture(picture);
		}
		if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
			if (inspectRasterImageStructure(bytes, RASTER_IMAGE_LIMITS).mimeType !== 'image/gif')
				return undefined;
			const { decodeGifFirstFrame } = await import('./gif-decode');
			const frame = decodeGifFirstFrame(bytes);
			return frame && rasterOfRgba(frame.width, frame.height, frame.rgba);
		}
	} catch {
		// Damaged, unsupported or over the limits.
	}
	return undefined;
}
