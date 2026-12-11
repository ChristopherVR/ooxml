/**
 * The samples of a PDF's DCT (JPEG) image. A JPEG has no alpha channel, so an image with a soft or
 * stencil mask is decoded here and written as a PNG with the mask as its alpha. Loaded on demand,
 * with its decoder, only by such images.
 */
import { decodeInspectedJpeg } from '../drawingml/jpeg-raster';
import { RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';

/** Whether a `width` x `height` picture is within the raster limits a decode may allocate. */
export function decodable(width: number, height: number): boolean {
	const { maxDimension, maxPixels } = RASTER_IMAGE_LIMITS;
	return width <= maxDimension && height <= maxDimension && width * height <= maxPixels;
}

/**
 * The interleaved RGB samples of a 1- or 3-component JPEG at `width` x `height`, or undefined when
 * the picture is damaged or of another size than its dictionary says. The caller checks `decodable`
 * first.
 */
export async function jpegPixels(
	bytes: Uint8Array,
	width: number,
	height: number,
): Promise<Uint8Array | undefined> {
	try {
		// The decoder refuses a frame larger than these pixels before it allocates its planes.
		return (await decodeInspectedJpeg(bytes, { pixelWidth: width, pixelHeight: height })).rgb;
	} catch {
		return undefined;
	}
}
