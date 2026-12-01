import { describe, expect, it } from 'vitest';
import { deflateSync } from 'node:zlib';
import { readFileSync } from 'node:fs';
import { decodeBmp } from './bmp-inspection';
import { RASTER_IMAGE_LIMITS } from './raster-image';
import { decodeTiffPicture, inspectTiff } from './tiff-picture';

const faxCases = JSON.parse(
	readFileSync(new URL('../pdf/__fixtures__/ccitt.json', import.meta.url), 'utf8'),
) as {
	name: string;
	width: number;
	height: number;
	k: number;
	encodedByteAlign: boolean;
	data: string;
	expected: string;
}[];

describe('legacy raster pictures used in Word documents', () => {
	it.each(faxCases)('decodes TIFF fax $name', async (entry) => {
		const encoded = Buffer.from(entry.data, 'base64');
		const expected = Buffer.from(entry.expected, 'base64');
		const compression = entry.k < 0 ? 4 : entry.encodedByteAlign ? 2 : 3;
		const tags = [
			[256, entry.width],
			[257, entry.height],
			[258, 1],
			[259, compression],
			[262, 1],
			[273, 122],
			[279, encoded.length],
			[292, entry.k > 0 ? 1 : 0],
			[293, 0],
		];
		const tiff = new Uint8Array(122 + encoded.length);
		const view = new DataView(tiff.buffer);
		tiff.set([0x49, 0x49, 42, 0, 8]);
		view.setUint16(8, tags.length, true);
		for (const [index, [tag, value]] of tags.entries()) {
			const at = 10 + index * 12;
			view.setUint16(at, tag!, true);
			view.setUint16(at + 2, 4, true);
			view.setUint32(at + 4, 1, true);
			view.setUint32(at + 8, value!, true);
		}
		tiff.set(encoded, 122);
		const { width, height, rgb } = await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS));
		const stride = Math.ceil(width / 8);
		const red = rgb.filter((_, i) => i % 3 === 0);
		expect(red).toEqual(
			Uint8Array.from({ length: width * height }, (_, i) => {
				const x = i % width;
				const y = Math.floor(i / width);
				return expected[y * stride + (x >>> 3)]! & (0x80 >>> (x & 7)) ? 255 : 0;
			}),
		);
	});
	it('unpacks palette TIFF samples across rows with spare bits', async () => {
		const picture = await decodeTiffPicture({
			pixelWidth: 3,
			pixelHeight: 2,
			samples: 1,
			bits: [2],
			photometric: 3,
			palette: [0, 65535, 0, 0, 0, 0, 65535, 0, 0, 0, 0, 65535],
			predictor: 1,
			alpha: 0,
			stride: 1,
			strips: [{ encoded: Uint8Array.of(0b01101111, 0b11100100), decodedSize: 2 }],
			compression: 1,
		});
		expect(picture.rgb).toEqual(
			Uint8Array.of(255, 0, 0, 0, 255, 0, 0, 0, 255, 0, 0, 255, 0, 255, 0, 255, 0, 0),
		);
	});

	it('decodes Deflate TIFF tiles with a per-tile predictor and clips padded edges', async () => {
		const tiles = [10, 50, 100, 150].map((first) => {
			const pixels = new Uint8Array(256).fill(1);
			for (let row = 0; row < 16; row++) pixels[row * 16] = first;
			return deflateSync(pixels);
		});
		const tags = [
			[256, 17],
			[257, 17],
			[258, 8],
			[259, 8],
			[262, 1],
			[317, 2],
			[322, 16],
			[323, 16],
			[324, 134],
			[325, 150],
		] as const;
		const tiff = new Uint8Array(166 + tiles.reduce((size, tile) => size + tile.length, 0));
		const view = new DataView(tiff.buffer);
		tiff.set([0x49, 0x49, 42, 0, 8]);
		view.setUint16(8, tags.length, true);
		for (const [index, [tag, value]] of tags.entries()) {
			const at = 10 + index * 12;
			view.setUint16(at, tag, true);
			view.setUint16(at + 2, 4, true);
			view.setUint32(at + 4, tag >= 324 ? 4 : 1, true);
			view.setUint32(at + 8, value, true);
		}
		let offset = 166;
		for (const [index, tile] of tiles.entries()) {
			view.setUint32(134 + index * 4, offset, true);
			view.setUint32(150 + index * 4, tile.length, true);
			tiff.set(tile, offset);
			offset += tile.length;
		}
		const { width, height, rgb } = await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS));
		const red = (x: number, y: number) => rgb[(y * width + x) * 3];
		expect([width, height]).toEqual([17, 17]);
		expect([red(15, 0), red(16, 0), red(0, 15), red(0, 16), red(16, 16)]).toEqual([
			25, 50, 10, 100, 150,
		]);
	});

	it.each([
		[4, [2, 0x10, 0, 5, 0x10, 0x10, 0x10, 0, 0, 1]],
		[8, [1, 1, 1, 0, 0, 5, 1, 0, 1, 0, 1, 0, 0, 1]],
	] as const)('reads encoded and absolute BMP RLE%d runs with padding', (depth, data) => {
		const bmp = new Uint8Array(62 + data.length);
		const header = new DataView(bmp.buffer);
		bmp.set([0x42, 0x4d]);
		header.setUint32(10, 62, true);
		header.setUint32(14, 40, true);
		header.setInt32(18, 7, true);
		header.setInt32(22, 1, true);
		header.setUint16(26, 1, true);
		header.setUint16(28, depth, true);
		header.setUint32(30, depth === 4 ? 2 : 1, true);
		header.setUint32(46, 2, true);
		bmp.set([0, 0, 0, 0, 0, 0, 255, 0], 54);
		bmp.set(data, 62);
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)?.rgb.filter((_, i) => i % 3 === 0)).toEqual(
			Uint8Array.of(255, 0, 255, 0, 255, 0, 255),
		);
		expect(decodeBmp(bmp.subarray(0, -1), RASTER_IMAGE_LIMITS)).toBeUndefined();
	});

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

	it('decodes explicit alpha bitfields without treating RGBX as transparent', () => {
		const bmp = new Uint8Array(74);
		const view = new DataView(bmp.buffer);
		bmp.set([0x42, 0x4d]);
		view.setUint32(10, 70, true);
		view.setUint32(14, 40, true);
		view.setInt32(18, 1, true);
		view.setInt32(22, 1, true);
		view.setUint16(26, 1, true);
		view.setUint16(28, 32, true);
		view.setUint32(30, 6, true);
		for (const [i, mask] of [0x00ff0000, 0x0000ff00, 0x000000ff, 0xff000000].entries())
			view.setUint32(54 + i * 4, mask, true);
		view.setUint32(70, 0x80123456, true);
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)).toEqual({
			width: 1,
			height: 1,
			rgb: Uint8Array.of(0x12, 0x34, 0x56),
			alpha: Uint8Array.of(128),
		});
		view.setUint32(30, 0, true);
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)?.alpha).toBeUndefined();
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
			const compressed = deflateSync(Uint8Array.of(7, 8, 9));
			const deflateTiff = new Uint8Array(116 + compressed.length);
			deflateTiff.set(tiff.subarray(0, 116));
			deflateTiff.set(compressed, 116);
			const deflateView = new DataView(deflateTiff.buffer);
			for (const compression of [8, 32946]) {
				deflateView.setUint16(10 + 3 * 12 + 8, compression, little);
				deflateView.setUint32(10 + 7 * 12 + 8, compressed.length, little);
				expect(
					(await decodeTiffPicture(inspectTiff(deflateView, RASTER_IMAGE_LIMITS))).rgb,
				).toEqual(Uint8Array.of(7, 8, 9));
			}
			const last = deflateTiff.length - 1;
			deflateTiff[last] = deflateTiff[last]! ^ 1;
			expect(() => inspectTiff(deflateView, RASTER_IMAGE_LIMITS)).toThrow(
				'Invalid TIFF Deflate strip.',
			);
		},
	);
});
