import { bmpEncodedImage } from '../drawingml/bmp-inspection';
import { decodeLegacyRaster } from '../drawingml/legacy-raster';
import { encodePng } from '../drawingml/raster-encode';
import {
	inspectRasterImageStructure,
	RasterImageError,
	type ImageLimits,
} from '../drawingml/raster-image';

/**
 * The picture of a BMP the browser may not draw (`inspectPicture` marks it `decode`) or of a TIFF
 * file's first image: the JPEG or PNG a BMP carries as it is, anything else decoded to a PNG.
 */
export async function decodedPicture(
	bytes: Uint8Array,
	limits: ImageLimits,
): Promise<{ mimeType: 'image/png' | 'image/jpeg'; bytes: Uint8Array }> {
	const encoded = bmpEncodedImage(bytes);
	if (encoded) {
		const info = inspectRasterImageStructure(encoded.bytes, limits);
		const { mimeType, pixelWidth, pixelHeight } = info;
		if (mimeType === 'image/gif' || pixelWidth !== encoded.width || pixelHeight !== encoded.height)
			throw new RasterImageError('invalid-image', 'Invalid picture in a BMP file.');
		return { mimeType, bytes: encoded.bytes.slice() };
	}
	const raster = await decodeLegacyRaster(bytes);
	if (!raster) throw new RasterImageError('invalid-image', 'The picture could not be decoded.');
	const { width, height, rgb, alpha } = raster;
	const png = encodePng(width, height, rgb, alpha);
	if (png.length > limits.maxImageBytes)
		throw new RasterImageError('image-limit', 'The decoded picture exceeds the PNG byte limit.');
	return { mimeType: 'image/png', bytes: png };
}
