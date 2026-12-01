import type { DecodedRaster } from './raster-decode';
import { decodeInspectedJpeg } from './jpeg-raster';
import { inspectRasterImageStructure, RasterImageError, type ImageLimits } from './raster-image';
import type { TiffPicture } from './tiff-picture';

export interface TiffJpeg {
	tables: Uint8Array | undefined;
	blockWidth: number;
	blockHeight: number;
	across: number;
	limits: ImageLimits;
}

function invalidJpeg(): never {
	throw new RasterImageError('invalid-image', 'Invalid TIFF JPEG block.');
}

/** TIFF 6.0 JPEG segments can share a tables-only JPEG stream. */
function withTables(tables: Uint8Array | undefined, segment: Uint8Array): Uint8Array {
	if (segment[0] !== 0xff || segment[1] !== 0xd8) return invalidJpeg();
	if (!tables) return segment;
	if (
		tables[0] !== 0xff ||
		tables[1] !== 0xd8 ||
		tables[tables.length - 2] !== 0xff ||
		tables[tables.length - 1] !== 0xd9
	)
		return invalidJpeg();
	const tableEnd = tables.length - 2;
	const jpeg = new Uint8Array(tableEnd + segment.length - 2);
	jpeg.set(tables.subarray(0, tableEnd));
	jpeg.set(segment.subarray(2), tableEnd);
	return jpeg;
}

export async function decodeTiffJpeg(picture: TiffPicture, jpeg: TiffJpeg): Promise<DecodedRaster> {
	const { pixelWidth: width, pixelHeight: height } = picture;
	const rgb = new Uint8Array(width * height * 3);
	for (const [index, { encoded }] of picture.strips.entries()) {
		const left = (index % jpeg.across) * jpeg.blockWidth;
		const top = Math.floor(index / jpeg.across) * jpeg.blockHeight;
		const columns = Math.min(jpeg.blockWidth, width - left);
		const rows = Math.min(jpeg.blockHeight, height - top);
		const stream = withTables(jpeg.tables, encoded);
		const info = inspectRasterImageStructure(stream, jpeg.limits);
		if (
			info.mimeType !== 'image/jpeg' ||
			info.pixelWidth !== jpeg.blockWidth ||
			info.pixelHeight < rows ||
			info.pixelHeight > jpeg.blockHeight
		)
			return invalidJpeg();
		const pixels = await decodeInspectedJpeg(stream, info, picture.photometric === 6);
		const stride = pixels.width * 3;
		for (let y = 0; y < rows; y++)
			rgb.set(
				pixels.rgb.subarray(y * stride, y * stride + columns * 3),
				((top + y) * width + left) * 3,
			);
	}
	return { width, height, rgb };
}
