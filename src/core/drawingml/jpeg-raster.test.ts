import { describe, expect, it } from 'vitest';
import { manyScanJpeg } from '../test-support/many-scan-jpeg';
import { decodeInspectedJpeg, jpegScansTooOften } from './jpeg-raster';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from './raster-image';
import { decodeTiffJpeg } from './tiff-jpeg';
import type { TiffPicture } from './tiff-picture';

const decode = (bytes: Uint8Array) =>
	decodeInspectedJpeg(bytes, inspectRasterImageStructure(bytes, RASTER_IMAGE_LIMITS));

describe('the scans of a JPEG', () => {
	it('decodes as many as ordinary encoders write for the largest picture', async () => {
		expect((await decode(manyScanJpeg(64, 48, 12))).rgb).toHaveLength(64 * 48 * 3);
		expect(jpegScansTooOften(manyScanJpeg(64, 48, 32), RASTER_IMAGE_LIMITS.maxPixels)).toBe(false);
	});

	it('goes by the pixels times the scans, before anything is decoded', async () => {
		// Two megapixels take 256 scans.
		await expect(decode(manyScanJpeg(1600, 1248, 257))).rejects.toThrow('too many scans');
		expect(jpegScansTooOften(manyScanJpeg(1600, 1248, 256), 1600 * 1248)).toBe(false);
	});

	it('holds all strips of a TIFF to one limit', async () => {
		const encoded = manyScanJpeg(1600, 1248, 100);
		const tiff = (strips: number) =>
			decodeTiffJpeg(
				{
					pixelWidth: 1600,
					pixelHeight: 1248 * strips,
					photometric: 1,
					strips: Array.from({ length: strips }, () => ({ encoded })),
				} as unknown as TiffPicture,
				{
					tables: undefined,
					blockWidth: 1600,
					blockHeight: 1248,
					across: 1,
					limits: RASTER_IMAGE_LIMITS,
				},
			);
		expect((await tiff(1)).height).toBe(1248);
		await expect(tiff(3)).rejects.toThrow('too many scans');
	});
});
