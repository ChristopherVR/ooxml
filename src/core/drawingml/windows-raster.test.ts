import { describe, expect, it } from 'vitest';
import { decodeBmp } from './bmp-inspection';
import { RASTER_IMAGE_LIMITS } from './raster-image';
import { decodeTiffPicture, inspectTiff } from './tiff-picture';

describe('legacy raster pictures used in Word documents', () => {
	it('reads a padded, bottom-up 24-bit BMP in RGB order', () => {
		const bmp = new Uint8Array(62);
		const header = new DataView(bmp.buffer);
		bmp.set([0x42, 0x4d]);
		header.setUint32(10, 54, true);
		header.setUint32(14, 40, true);
		header.setInt32(18, 1, true);
		header.setInt32(22, 2, true);
		header.setUint16(26, 1, true);
		header.setUint16(28, 24, true);
		bmp.set([3, 2, 1, 0, 6, 5, 4, 0], 54);
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)).toEqual({
			width: 1,
			height: 2,
			rgb: Uint8Array.of(4, 5, 6, 1, 2, 3),
		});
		expect(decodeBmp(bmp.subarray(0, 59), RASTER_IMAGE_LIMITS)).toBeUndefined();
	});

	it('decodes a top-down indexed BMP with row padding', () => {
		const bmp = new Uint8Array(66);
		const header = new DataView(bmp.buffer);
		bmp.set([0x42, 0x4d]);
		header.setUint32(10, 62, true);
		header.setUint32(14, 40, true);
		header.setInt32(18, 3, true);
		header.setInt32(22, -1, true);
		header.setUint16(26, 1, true);
		header.setUint16(28, 4, true);
		header.setUint32(46, 2, true);
		bmp.set([0, 0, 255, 0, 255, 0, 0, 0, 0x10, 0x10], 54);
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)?.rgb).toEqual(
			Uint8Array.of(0, 0, 255, 255, 0, 0, 0, 0, 255),
		);
		bmp[62] = 0x20;
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)).toBeUndefined();
	});

	it('scales RGB565 bitfields to 8-bit channels', () => {
		const bmp = new Uint8Array(70);
		const header = new DataView(bmp.buffer);
		bmp.set([0x42, 0x4d]);
		header.setUint32(10, 66, true);
		header.setUint32(14, 40, true);
		header.setInt32(18, 2, true);
		header.setInt32(22, 1, true);
		header.setUint16(26, 1, true);
		header.setUint16(28, 16, true);
		header.setUint32(30, 3, true);
		header.setUint32(54, 0xf800, true);
		header.setUint32(58, 0x07e0, true);
		header.setUint32(62, 0x001f, true);
		header.setUint16(66, 0xf800 | (32 << 5), true);
		header.setUint16(68, 0x001f, true);
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)?.rgb).toEqual(Uint8Array.of(255, 130, 0, 0, 0, 255));
		header.setUint32(58, 0xf800, true);
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)).toBeUndefined();
	});

	it.each([true, false])(
		'reads an uncompressed RGB TIFF strip (little endian: %s)',
		async (little) => {
			const entries = [
				[256, 3, 1, 1], // ImageWidth
				[257, 3, 1, 1], // ImageLength
				[258, 3, 3, 110], // BitsPerSample
				[259, 3, 1, 1], // Compression
				[262, 3, 1, 2], // PhotometricInterpretation: RGB
				[273, 4, 1, 116], // StripOffsets
				[277, 3, 1, 3], // SamplesPerPixel
				[279, 4, 1, 3], // StripByteCounts
			] as const;
			const tiff = new Uint8Array(119);
			const view = new DataView(tiff.buffer);
			tiff.set(little ? [0x49, 0x49] : [0x4d, 0x4d]);
			view.setUint16(2, 42, little);
			view.setUint32(4, 8, little);
			view.setUint16(8, entries.length, little);
			for (const [index, [tag, type, count, value]] of entries.entries()) {
				const at = 10 + index * 12;
				view.setUint16(at, tag, little);
				view.setUint16(at + 2, type, little);
				view.setUint32(at + 4, count, little);
				if (type === 3 && count === 1) view.setUint16(at + 8, value, little);
				else view.setUint32(at + 8, value, little);
			}
			for (const at of [110, 112, 114]) view.setUint16(at, 8, little);
			tiff.set([7, 8, 9], 116);
			expect(await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS))).toEqual({
				width: 1,
				height: 1,
				rgb: Uint8Array.of(7, 8, 9),
			});
			expect(() => inspectTiff(new DataView(tiff.buffer, 0, 118), RASTER_IMAGE_LIMITS)).toThrow(
				'Invalid or overlapping TIFF strip range.',
			);
		},
	);
});
