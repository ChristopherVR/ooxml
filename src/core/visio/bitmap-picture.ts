import { decodeBmp } from '../drawingml/bmp-inspection';
import { encodePng } from '../drawingml/raster-encode';
import { RASTER_IMAGE_LIMITS, type RasterImageInfo } from '../drawingml/raster-image';
import { VISIO_BITMAP_MAX_BYTES } from './media';

const HEADERS = 54;
const MASKS = 12;

/**
 * The bitmap as the PNG Visio itself exports it as: the same pixels, with the fourth byte of an
 * uncompressed 32-bit pixel as straight alpha, which browsers ignore in a BMP, whatever the version
 * of its header. A bitmap with three colour masks is opaque; Visio saves those with a pixel offset
 * that leaves out the masks. One with a mask for alpha, which Visio neither saves nor shows, is
 * drawn as the file says. Undefined for a bitmap that cannot be decoded.
 */
export function visioBitmapToPng(
	bytes: Uint8Array,
): (RasterImageInfo & { bytes: Uint8Array }) | undefined {
	if (bytes.length < HEADERS || bytes.length > VISIO_BITMAP_MAX_BYTES) return undefined;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const start = view.getUint32(10, true);
	const header = view.getUint32(14, true);
	const compression = header >= 40 ? view.getUint32(30, true) : undefined;
	let source = bytes;
	if (compression === 3 && header === 40 && start === HEADERS) {
		source = bytes.slice();
		new DataView(source.buffer).setUint32(10, HEADERS + MASKS, true);
	}
	const raster = decodeBmp(source, {
		...RASTER_IMAGE_LIMITS,
		maxImageBytes: VISIO_BITMAP_MAX_BYTES,
	});
	if (!raster) return undefined;
	const { width, height, rgb } = raster;
	let { alpha } = raster;
	if (compression === 0 && view.getUint16(28, true) === 32) {
		const topDown = view.getInt32(22, true) < 0;
		let translucent = false;
		alpha = new Uint8Array(width * height);
		for (let y = 0; y < height; y++) {
			let at = start + (topDown ? y : height - 1 - y) * width * 4 + 3;
			for (let x = 0; x < width; x++, at += 4) {
				const value = bytes[at]!;
				alpha[y * width + x] = value;
				if (value !== 255) translucent = true;
			}
		}
		if (!translucent) alpha = undefined;
	}
	return {
		mimeType: 'image/png',
		pixelWidth: width,
		pixelHeight: height,
		bytes: encodePng(width, height, rgb, alpha),
	};
}
