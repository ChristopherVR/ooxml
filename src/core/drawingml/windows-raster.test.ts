import { describe, expect, it } from 'vitest';
import { deflateSync } from 'node:zlib';
import { readFileSync } from 'node:fs';
import { encode as encodeJpeg } from 'jpeg-js';
import { decodeBmp } from './bmp-inspection';
import { RASTER_IMAGE_LIMITS } from './raster-image';
import { decodeTiffPicture } from './tiff-decode';
import { inspectTiff } from './tiff-picture';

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
	it('interleaves separate TIFF planes and resets the predictor for each strip', async () => {
		const tags = [
			[256, 2, 1],
			[257, 2, 1],
			[258, 134, 3],
			[262, 2, 1],
			[273, 146, 6],
			[277, 3, 1],
			[278, 1, 1],
			[279, 170, 6],
			[284, 2, 1],
			[317, 2, 1],
		];
		const tiff = new Uint8Array(206);
		const view = new DataView(tiff.buffer);
		tiff.set([0x49, 0x49, 42, 0, 8]);
		view.setUint16(8, tags.length, true);
		for (const [index, [tag, value, count]] of tags.entries()) {
			const at = 10 + index * 12;
			view.setUint16(at, tag!, true);
			view.setUint16(at + 2, 4, true);
			view.setUint32(at + 4, count!, true);
			view.setUint32(at + 8, value!, true);
		}
		for (let i = 0; i < 3; i++) view.setUint32(134 + i * 4, 8, true);
		for (let i = 0; i < 6; i++) {
			view.setUint32(146 + i * 4, 194 + i * 2, true);
			view.setUint32(170 + i * 4, 2, true);
		}
		tiff.set([10, 1, 20, 2, 30, 3, 40, 4, 50, 5, 60, 6], 194);
		expect((await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS))).rgb).toEqual(
			Uint8Array.of(10, 30, 50, 11, 33, 55, 20, 40, 60, 22, 44, 66),
		);
	});

	it.each([true, false])(
		'undoes the 16-bit TIFF predictor in file byte order (%s)',
		async (little) => {
			const tags = [
				[256, 3],
				[257, 1],
				[258, 16],
				[259, 1],
				[262, 1],
				[273, 110],
				[279, 6],
				[317, 2],
			];
			const tiff = new Uint8Array(116);
			const view = new DataView(tiff.buffer);
			tiff.fill(little ? 0x49 : 0x4d, 0, 2);
			view.setUint16(2, 42, little);
			view.setUint32(4, 8, little);
			view.setUint16(8, tags.length, little);
			for (const [index, [tag, value]] of tags.entries()) {
				const at = 10 + index * 12;
				view.setUint16(at, tag!, little);
				view.setUint16(at + 2, 4, little);
				view.setUint32(at + 4, 1, little);
				view.setUint32(at + 8, value!, little);
			}
			view.setUint16(110, 0x8080, little);
			view.setUint16(112, 0x7f7f, little);
			view.setUint16(114, 1, little);
			expect((await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS))).rgb).toEqual(
				Uint8Array.of(128, 128, 128, 255, 255, 255, 0, 0, 0),
			);
		},
	);

	it('reads an old JPEG TIFF that references a complete interchange stream', async () => {
		const jpeg = encodeJpeg({ width: 1, height: 1, data: Uint8Array.of(0, 0, 0, 255) }).data;
		const tags = [
			[256, 1],
			[257, 1],
			[258, 122],
			[259, 6],
			[262, 6],
			[277, 3],
			[513, 128],
			[514, jpeg.length],
		];
		const tiff = new Uint8Array(128 + jpeg.length);
		const view = new DataView(tiff.buffer);
		tiff.set([0x49, 0x49, 42, 0, 8]);
		view.setUint16(8, tags.length, true);
		for (const [index, [tag, value]] of tags.entries()) {
			const at = 10 + index * 12;
			view.setUint16(at, tag!, true);
			view.setUint16(at + 2, tag === 258 ? 3 : 4, true);
			view.setUint32(at + 4, tag === 258 ? 3 : 1, true);
			view.setUint32(at + 8, value!, true);
		}
		for (const i of [122, 124, 126]) view.setUint16(i, 8, true);
		tiff.set(jpeg, 128);
		expect(await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS))).toEqual({
			width: 1,
			height: 1,
			rgb: Uint8Array.of(0, 0, 0),
		});
	});

	it('decodes a TIFF JPEG strip with separate tables and RGB component IDs', async () => {
		// libtiff/Pillow writes an abbreviated strip and a JPEGTables field for this RGB image.
		const tiff = Buffer.from(
			'SUkqADIAAAD/2P/AABEIAAIAAwNSEQBHEQBCEQD/2gAMA1IARwBCAAA/AOPqvXaV/9kLAAABAwABAAAAAwAAAAEBAwABAAAAAgAAAAIBAwADAAAAvAAAAAMBAwABAAAABwAAAAYBAwABAAAAAgAAABEBBAABAAAACAAAABUBAwABAAAAAwAAABYBAwABAAAAAgAAABcBBAABAAAAKgAAABwBAwABAAAAAQAAAFsBBwAhAQAAwgAAAAAAAAAIAAgACAD/2P/bAEMACAYGBwYFCAcHBwkJCAoMFA0MCwsMGRITDxQdGh8eHRocHCAkLicgIiwjHBwoNyksMDE0NDQfJzk9ODI8LjM0Mv/EAB8AAAEFAQEBAQEBAAAAAAAAAAABAgMEBQYHCAkKC//EALUQAAIBAwMCBAMFBQQEAAABfQECAwAEEQUSITFBBhNRYQcicRQygZGhCCNCscEVUtHwJDNicoIJChYXGBkaJSYnKCkqNDU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6g4SFhoeIiYqSk5SVlpeYmZqio6Slpqeoqaqys7S1tre4ubrCw8TFxsfIycrS09TV1tfY2drh4uPk5ebn6Onq8fLz9PX29/j5+v/Z',
			'base64',
		);
		const view = new DataView(tiff.buffer, tiff.byteOffset, tiff.byteLength);
		expect(await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS))).toEqual({
			width: 3,
			height: 2,
			rgb: Uint8Array.from(Array.from({ length: 6 }, () => [80, 120, 180]).flat()),
		});
	});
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

	it('reconstructs an old JPEG TIFF from separate Q/DC/AC tables and strip data without tag 513', async () => {
		const jpeg = encodeJpeg(
			{
				width: 2,
				height: 2,
				data: Uint8Array.of(200, 40, 20, 255, 200, 40, 20, 255, 200, 40, 20, 255, 200, 40, 20, 255),
			},
			95,
		).data;
		// Extract DQT, DHT, and raw SOS entropy data from the standard JPEG
		const qTables = new Map<number, Uint8Array>();
		const dcTables = new Map<number, Uint8Array>();
		const acTables = new Map<number, Uint8Array>();
		let scanData: Uint8Array = new Uint8Array(0);
		let pos = 2;
		while (pos + 4 <= jpeg.length) {
			const marker = (jpeg[pos]! << 8) | jpeg[pos + 1]!;
			const len = (jpeg[pos + 2]! << 8) | jpeg[pos + 3]!;
			if (marker === 0xffdb) {
				let p = pos + 4;
				const end = pos + 2 + len;
				while (p < end) {
					const id = jpeg[p++]! & 0x0f;
					qTables.set(id, jpeg.subarray(p, p + 64));
					p += 64;
				}
			} else if (marker === 0xffc4) {
				let p = pos + 4;
				const end = pos + 2 + len;
				while (p < end) {
					const tcTh = jpeg[p++]!;
					const cls = tcTh >>> 4;
					const id = tcTh & 0x0f;
					let sym = 0;
					for (let i = 0; i < 16; i++) sym += jpeg[p + i]!;
					const tbl = jpeg.subarray(p, p + 16 + sym);
					(cls === 0 ? dcTables : acTables).set(id, tbl);
					p += 16 + sym;
				}
			} else if (marker === 0xffda) {
				scanData = jpeg.subarray(pos + 2 + len, jpeg.length - 2);
				break;
			}
			pos += 2 + len;
		}
		const q0 = qTables.get(0)!;
		const q1 = qTables.get(1) ?? q0;
		const dc0 = dcTables.get(0)!;
		const dc1 = dcTables.get(1) ?? dc0;
		const ac0 = acTables.get(0)!;
		const ac1 = acTables.get(1) ?? ac0;

		const payloadParts: Uint8Array[] = [];
		const alloc = (bytes: Uint8Array) => {
			const off = dataOffset;
			payloadParts.push(bytes);
			dataOffset += bytes.length;
			return off;
		};
		const tagCount = 12;
		const ifdEnd = 8 + 2 + tagCount * 12 + 4;
		let dataOffset = ifdEnd;
		const bitsOff = alloc(new Uint8Array([8, 0, 8, 0, 8, 0]));
		const q0Off = alloc(q0);
		const q1Off = alloc(q1);
		const dc0Off = alloc(dc0);
		const dc1Off = alloc(dc1);
		const ac0Off = alloc(ac0);
		const ac1Off = alloc(ac1);
		const u32Triple = (a: number, b: number, c: number) => {
			const buf = new Uint8Array(12);
			const dv = new DataView(buf.buffer);
			dv.setUint32(0, a, true);
			dv.setUint32(4, b, true);
			dv.setUint32(8, c, true);
			return buf;
		};
		const qListOff = alloc(u32Triple(q0Off, q1Off, q1Off));
		const dcListOff = alloc(u32Triple(dc0Off, dc1Off, dc1Off));
		const acListOff = alloc(u32Triple(ac0Off, ac1Off, ac1Off));
		const subOff = alloc(new Uint8Array([1, 0, 1, 0]));
		const scanOff = alloc(scanData);

		const tiff = new Uint8Array(dataOffset);
		const view = new DataView(tiff.buffer);
		tiff.set([0x49, 0x49, 42, 0, 8]);
		view.setUint16(8, tagCount, true);
		const entries = [
			[256, 4, 1, 2],
			[257, 4, 1, 2],
			[258, 3, 3, bitsOff],
			[259, 3, 1, 6],
			[262, 3, 1, 6],
			[273, 4, 1, scanOff],
			[277, 3, 1, 3],
			[279, 4, 1, scanData.length],
			[519, 4, 3, qListOff],
			[520, 4, 3, dcListOff],
			[521, 4, 3, acListOff],
			[530, 3, 2, subOff],
		] as const;
		for (const [index, [tag, type, count, value]] of entries.entries()) {
			const at = 10 + index * 12;
			view.setUint16(at, tag, true);
			view.setUint16(at + 2, type, true);
			view.setUint32(at + 4, count, true);
			if (type === 3 && count === 1) view.setUint16(at + 8, value, true);
			else if (type === 3 && count === 2) {
				view.setUint16(at + 8, 1, true);
				view.setUint16(at + 10, 1, true);
			} else view.setUint32(at + 8, value, true);
		}
		let cursor = ifdEnd;
		for (const part of payloadParts) {
			tiff.set(part, cursor);
			cursor += part.length;
		}
		const decoded = await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS));
		expect([decoded.width, decoded.height]).toEqual([2, 2]);
		expect(decoded.rgb[0]!).toBeGreaterThan(180);
		expect(decoded.rgb[1]!).toBeLessThan(60);
		expect(decoded.rgb[2]!).toBeLessThan(40);
	});

	it('decodes CMYK, grayscale+alpha, and rotated TIFFs', async () => {
		// CMYK 1x1: C=0, M=255, Y=255, K=0 => Red (255, 0, 0)
		const cmyk = await decodeTiffPicture({
			pixelWidth: 1,
			pixelHeight: 1,
			samples: 4,
			bits: [8, 8, 8, 8],
			photometric: 5,
			palette: [],
			predictor: 1,
			alpha: 0,
			stride: 4,
			strips: [{ encoded: Uint8Array.of(0, 255, 255, 0), decodedSize: 4 }],
			compression: 1,
		});
		expect(cmyk.rgb).toEqual(Uint8Array.of(255, 0, 0));
		expect(cmyk.alpha).toBeUndefined();

		// Grayscale + unassociated alpha 1x1: gray=120, alpha=64
		const grayAlpha = await decodeTiffPicture({
			pixelWidth: 1,
			pixelHeight: 1,
			samples: 2,
			bits: [8, 8],
			photometric: 1,
			palette: [],
			predictor: 1,
			alpha: 2,
			stride: 2,
			strips: [{ encoded: Uint8Array.of(120, 64), decodedSize: 2 }],
			compression: 1,
		});
		expect(grayAlpha.rgb).toEqual(Uint8Array.of(120, 120, 120));
		expect(grayAlpha.alpha).toEqual(Uint8Array.of(64));

		// 2x1 RGB with Orientation=6 (90 deg CW) => 1x2 where top=pixel0, bottom=pixel1
		const rotated = await decodeTiffPicture({
			pixelWidth: 2,
			pixelHeight: 1,
			samples: 3,
			bits: [8, 8, 8],
			photometric: 2,
			palette: [],
			predictor: 1,
			alpha: 0,
			stride: 6,
			strips: [{ encoded: Uint8Array.of(10, 20, 30, 40, 50, 60), decodedSize: 6 }],
			orientation: 6,
			compression: 1,
		});
		expect([rotated.width, rotated.height]).toEqual([1, 2]);
		expect(rotated.rgb).toEqual(Uint8Array.of(10, 20, 30, 40, 50, 60));
	});

	it('decodes non-JPEG YCbCr TIFFs (1x1 and 2x2 subsampled)', async () => {
		// 2x2 YCbCr with 2x2 subsampling: 4 Y samples + Cb + Cr = 6 bytes
		// Pure gray Y=128, Cb=128, Cr=128 -> RGB(128, 128, 128)
		const sub = await decodeTiffPicture({
			pixelWidth: 2,
			pixelHeight: 2,
			samples: 3,
			bits: [8, 8, 8],
			photometric: 6,
			palette: [],
			predictor: 1,
			alpha: 0,
			stride: 6,
			ycbcrSubsampling: [2, 2],
			strips: [{ encoded: Uint8Array.of(100, 150, 200, 50, 128, 128), decodedSize: 6 }],
			compression: 1,
		});
		expect(sub.rgb).toEqual(Uint8Array.of(100, 100, 100, 150, 150, 150, 200, 200, 200, 50, 50, 50));
	});

	it('decodes CIELab (8) and ICCLab (9) TIFFs', async () => {
		// L*=100 (255), a*=0, b*=0 -> white (255, 255, 255)
		const cieWhite = await decodeTiffPicture({
			pixelWidth: 1,
			pixelHeight: 1,
			samples: 3,
			bits: [8, 8, 8],
			photometric: 8,
			palette: [],
			predictor: 1,
			alpha: 0,
			stride: 3,
			strips: [{ encoded: Uint8Array.of(255, 0, 0), decodedSize: 3 }],
			compression: 1,
		});
		expect(cieWhite.rgb[0]!).toBeGreaterThanOrEqual(254);
		expect(cieWhite.rgb[1]!).toBeGreaterThanOrEqual(254);
		expect(cieWhite.rgb[2]!).toBeGreaterThanOrEqual(254);

		// ICCLab: L*=0, a*=0 (128), b*=0 (128) -> black (0, 0, 0)
		const iccBlack = await decodeTiffPicture({
			pixelWidth: 1,
			pixelHeight: 1,
			samples: 3,
			bits: [8, 8, 8],
			photometric: 9,
			palette: [],
			predictor: 1,
			alpha: 0,
			stride: 3,
			strips: [{ encoded: Uint8Array.of(0, 128, 128), decodedSize: 3 }],
			compression: 1,
		});
		expect(iccBlack.rgb).toEqual(Uint8Array.of(0, 0, 0));
	});

	it('decodes CMYK+alpha, unspecified extra samples, signed int, and 32-bit float predictor=3 TIFFs', async () => {
		// CMYK + unassociated alpha (5 samples)
		const cmykAlpha = await decodeTiffPicture({
			pixelWidth: 1,
			pixelHeight: 1,
			samples: 5,
			bits: [8, 8, 8, 8, 8],
			photometric: 5,
			palette: [],
			predictor: 1,
			alpha: 2,
			stride: 5,
			strips: [{ encoded: Uint8Array.of(255, 0, 255, 0, 128), decodedSize: 5 }],
			compression: 1,
		});
		expect(cmykAlpha.rgb).toEqual(Uint8Array.of(0, 255, 0));
		expect(cmykAlpha.alpha).toEqual(Uint8Array.of(128));

		// RGB + unspecified extra channel (ExtraSamples = 0): extra channel ignored
		const rgbExtra = await decodeTiffPicture({
			pixelWidth: 1,
			pixelHeight: 1,
			samples: 4,
			bits: [8, 8, 8, 8],
			photometric: 2,
			palette: [],
			predictor: 1,
			alpha: 0,
			stride: 4,
			strips: [{ encoded: Uint8Array.of(10, 20, 30, 99), decodedSize: 4 }],
			compression: 1,
		});
		expect(rgbExtra.rgb).toEqual(Uint8Array.of(10, 20, 30));
		expect(rgbExtra.alpha).toBeUndefined();

		// Signed 8-bit grayscale: -128 -> 0, 0 -> 128, 127 -> 255
		const signedGray = await decodeTiffPicture({
			pixelWidth: 3,
			pixelHeight: 1,
			samples: 1,
			bits: [8],
			photometric: 1,
			palette: [],
			predictor: 1,
			alpha: 0,
			sampleFormat: 2,
			stride: 3,
			strips: [{ encoded: Uint8Array.of(0x80, 0x00, 0x7f), decodedSize: 3 }],
			compression: 1,
		});
		expect(signedGray.rgb).toEqual(Uint8Array.of(0, 0, 0, 128, 128, 128, 255, 255, 255));

		// 32-bit IEEE float grayscale 2x1 with Predictor = 3 (little-endian)
		// Values: 0.0 (0x00000000) and 1.0 (0x3f800000)
		// Big-endian byte planes: [0x00, 0x3f], [0x00, 0x80], [0x00, 0x00], [0x00, 0x00]
		// Horizontal diff (stride=1): 0x00, 0x3f, (0x00-0x3f)&ff=0xc1, (0x80-0x00)=0x80, (0x00-0x80)&ff=0x80, 0x00, 0x00, 0x00
		const predBytes = Uint8Array.of(0x00, 0x3f, 0xc1, 0x80, 0x80, 0x00, 0x00, 0x00);
		const floatImg = await decodeTiffPicture({
			pixelWidth: 2,
			pixelHeight: 1,
			samples: 1,
			bits: [32],
			photometric: 1,
			palette: [],
			predictor: 3,
			alpha: 0,
			sampleFormat: 3,
			littleEndian: true,
			stride: 8,
			strips: [{ encoded: predBytes, decodedSize: 8 }],
			compression: 1,
		});
		expect(floatImg.rgb).toEqual(Uint8Array.of(0, 0, 0, 255, 255, 255));
	});

	it('reads a BigTIFF (version 43) uncompressed RGB image and FillOrder=2 1-bit grayscale', async () => {
		// Minimal BigTIFF (little-endian): 16-byte header + 8-byte count + 8*20-byte entries + 8-byte nextIfd = 192
		const entries: [number, number, bigint, bigint][] = [
			[256, 4, 1n, 1n], // ImageWidth = 1
			[257, 4, 1n, 1n], // ImageLength = 1
			[258, 3, 3n, (8n << 32n) | (8n << 16n) | 8n], // BitsPerSample = [8,8,8] inline (6 <= 8 bytes!)
			[259, 3, 1n, 1n], // Compression = 1
			[262, 3, 1n, 2n], // Photometric = RGB
			[273, 16, 1n, 192n], // StripOffsets (LONG8) = 192
			[277, 3, 1n, 3n], // SamplesPerPixel = 3
			[279, 16, 1n, 3n], // StripByteCounts (LONG8) = 3
		];
		const buf = new Uint8Array(195);
		const view = new DataView(buf.buffer);
		buf.set([0x49, 0x49]);
		view.setUint16(2, 43, true);
		view.setUint16(4, 8, true);
		view.setUint16(6, 0, true);
		view.setBigUint64(8, 16n, true);
		view.setBigUint64(16, BigInt(entries.length), true);
		for (const [i, [tag, type, count, val]] of entries.entries()) {
			const at = 24 + i * 20;
			view.setUint16(at, tag, true);
			view.setUint16(at + 2, type, true);
			view.setBigUint64(at + 4, count, true);
			view.setBigUint64(at + 12, val, true);
		}
		buf.set([42, 84, 126], 192);
		const decoded = await decodeTiffPicture(inspectTiff(view, RASTER_IMAGE_LIMITS));
		expect(decoded).toEqual({ width: 1, height: 1, rgb: Uint8Array.of(42, 84, 126) });

		// FillOrder = 2 on 1-bit grayscale: 0x01 reversed is 0x80 -> first pixel white, second black
		const fill2 = await decodeTiffPicture({
			pixelWidth: 2,
			pixelHeight: 1,
			samples: 1,
			bits: [1],
			photometric: 1,
			palette: [],
			predictor: 1,
			alpha: 0,
			reverseBits: true,
			stride: 1,
			strips: [{ encoded: Uint8Array.of(0x01), decodedSize: 1 }],
			compression: 1,
		});
		expect(fill2.rgb).toEqual(Uint8Array.of(255, 255, 255, 0, 0, 0));
	});

	it('decodes V4 BI_BITFIELDS BMP with alpha mask and 2bpp indexed BMP', () => {
		// V4 header (108 bytes), compression = 3 (BI_BITFIELDS), non-zero alpha mask at offset 66
		const bmp = new Uint8Array(126);
		const view = new DataView(bmp.buffer);
		bmp.set([0x42, 0x4d]);
		view.setUint32(2, bmp.length, true);
		view.setUint32(10, 122, true);
		view.setUint32(14, 108, true);
		view.setInt32(18, 1, true);
		view.setInt32(22, 1, true);
		view.setUint16(26, 1, true);
		view.setUint16(28, 32, true);
		view.setUint32(30, 3, true);
		view.setUint32(54, 0x00ff0000, true);
		view.setUint32(58, 0x0000ff00, true);
		view.setUint32(62, 0x000000ff, true);
		view.setUint32(66, 0xff000000, true);
		view.setUint32(122, 0xc0112233, true);
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)).toEqual({
			width: 1,
			height: 1,
			rgb: Uint8Array.of(0x11, 0x22, 0x33),
			alpha: Uint8Array.of(0xc0),
		});
	});
});
