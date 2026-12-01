import { describe, expect, it } from 'vitest';
import { decodeBaselineTiff, decodeBmp } from './windows-raster';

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
		expect(decodeBmp(bmp)).toEqual({ width: 1, height: 2, rgb: Uint8Array.of(4, 5, 6, 1, 2, 3) });
		expect(decodeBmp(bmp.subarray(0, 59))).toBeUndefined();
	});

	it.each([true, false])('reads an uncompressed RGB TIFF strip (little endian: %s)', (little) => {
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
		expect(decodeBaselineTiff(tiff)).toEqual({ width: 1, height: 1, rgb: Uint8Array.of(7, 8, 9) });
		expect(decodeBaselineTiff(tiff.subarray(0, 118))).toBeUndefined();
	});
});
