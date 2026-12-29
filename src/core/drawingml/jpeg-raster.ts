import type { DecodedRaster } from './raster-decode';
import { RasterImageError, type RasterImageInfo } from './raster-image';

/** Pixels times scans a JPEG may have to be decoded: 32 passes over the largest picture. */
const MAX_SCANNED_PIXELS = 512_000_000;

/**
 * Whether decoding goes over the pixels too often. Each scan of a progressive JPEG passes over the
 * whole picture and can be a dozen bytes, so a small file can take minutes. Ordinary encoders write
 * about 10. FF DA never stands in picture data; one in metadata only makes the count higher.
 */
export function jpegScansTooOften(bytes: Uint8Array, pixels: number): boolean {
	let left = MAX_SCANNED_PIXELS / pixels;
	for (let at = bytes.indexOf(0xda); at > 0; at = bytes.indexOf(0xda, at + 1))
		if (bytes[at - 1] === 0xff && --left < 0) return true;
	return false;
}

/** Load the decoder in advance for callers that paint synchronously. */
export async function loadJpegDecoder(): Promise<typeof import('jpeg-js')> {
	const imported = await import('jpeg-js');
	return ('default' in imported ? imported.default : imported) as typeof import('jpeg-js');
}

/** Decode a bounded, inspected JPEG into interleaved RGB samples. */
export function decodeLoadedJpeg(
	decoder: typeof import('jpeg-js'),
	bytes: Uint8Array,
	info: Pick<RasterImageInfo, 'pixelWidth' | 'pixelHeight'>,
	colorTransform?: boolean,
	/** Of how many such JPEGs the picture is made; all of them together are held to the limit. */
	parts = 1,
): DecodedRaster {
	const { pixelWidth: width, pixelHeight: height } = info;
	if (jpegScansTooOften(bytes, width * height * parts))
		throw new RasterImageError('image-limit', 'JPEG has too many scans for its size.');
	const image = decoder.decode(bytes, {
		useTArray: true,
		formatAsRGBA: false,
		...(colorTransform !== undefined && { colorTransform }),
		tolerantDecoding: false,
		maxResolutionInMP: Math.ceil((width * height) / 1_000_000),
		maxMemoryUsageInMB: 256,
	});
	if (image.width !== width || image.height !== height || image.data.length !== width * height * 3)
		throw new RasterImageError('invalid-image', 'JPEG dimensions do not match its frame header.');
	return { width, height, rgb: image.data };
}

export async function decodeInspectedJpeg(
	bytes: Uint8Array,
	info: Pick<RasterImageInfo, 'pixelWidth' | 'pixelHeight'>,
	colorTransform?: boolean,
	parts = 1,
): Promise<DecodedRaster> {
	return decodeLoadedJpeg(await loadJpegDecoder(), bytes, info, colorTransform, parts);
}
