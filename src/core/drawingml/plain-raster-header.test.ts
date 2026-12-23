import { describe, expect, it } from 'vitest';

import { readPlainRasterHeader } from './plain-raster-header';

function file(start: string, write: (view: DataView) => void, length = 64): ArrayBuffer {
	const buffer = new ArrayBuffer(length);
	const view = new DataView(buffer);
	[...start].forEach((char, index) => view.setUint8(index, char.charCodeAt(0)));
	write(view);
	return buffer;
}
const webp = (chunk: string, write: (view: DataView) => void) =>
	file(`RIFF\0\0\0\0WEBP${chunk}`, write);

describe('readPlainRasterHeader', () => {
	it('reads the size of a GIF and a BMP', () => {
		const gif = file('GIF89a', (view) => {
			view.setUint16(6, 320, true);
			view.setUint16(8, 200, true);
		});
		expect(readPlainRasterHeader(gif)).toEqual({ type: 'image/gif', width: 320, height: 200 });
		const bmp = file('BM', (view) => {
			view.setUint32(14, 40, true);
			view.setInt32(18, 64, true);
			view.setInt32(22, -48, true);
		});
		expect(readPlainRasterHeader(bmp)).toEqual({ type: 'image/bmp', width: 64, height: 48 });
	});

	it('reads the three kinds of WebP', () => {
		const size = { type: 'image/webp', width: 300, height: 150 };
		const extended = webp('VP8X', (view) => {
			view.setUint16(24, 299, true);
			view.setUint16(27, 149, true);
		});
		const lossless = webp('VP8L', (view) => {
			view.setUint8(20, 0x2f);
			view.setUint32(21, 299 | (149 << 14), true);
		});
		const lossy = webp('VP8 ', (view) => {
			view.setUint16(26, 300, true);
			view.setUint16(28, 150, true);
		});
		for (const picture of [extended, lossless, lossy]) {
			expect(readPlainRasterHeader(picture)).toEqual(size);
		}
	});

	it('tells an animated GIF or WebP from a still one', () => {
		const gif = (frames: number, end = 64) =>
			file(
				'GIF89a',
				(view) => {
					view.setUint16(6, 4, true);
					view.setUint16(8, 4, true);
					view.setUint8(10, 0x80);
					// A color table of two colors, a comment, and frames of one data block each.
					let at = 19;
					const put = (...bytes: number[]) => {
						for (const byte of bytes) view.setUint8(at++, byte);
					};
					put(0x21, 0xfe, 2, 0x2c, 0x2c, 0);
					for (let frame = 0; frame < frames; frame++)
						put(0x2c, 0, 0, 0, 0, 4, 0, 4, 0, 0, 2, 1, 0x2c, 0);
					put(0x3b);
				},
				end,
			);
		expect(readPlainRasterHeader(gif(1))).toEqual({ type: 'image/gif', width: 4, height: 4 });
		expect(readPlainRasterHeader(gif(2))?.animated).toBe(true);
		expect(readPlainRasterHeader(gif(2).slice(0, 38))?.animated).toBeUndefined();
		const extended = (flags: number) =>
			readPlainRasterHeader(webp('VP8X', (view) => view.setUint8(20, flags)));
		expect(extended(2)?.animated).toBe(true);
		expect(extended(0x10)?.animated).toBeUndefined();
	});

	it('refuses other formats, empty and huge pictures, and a file cut short', () => {
		const gif = (width: number, length?: number) =>
			file(
				'GIF89a',
				(view) => {
					view.setUint16(6, width, true);
					view.setUint16(8, 10, true);
				},
				length,
			);
		expect(readPlainRasterHeader(gif(0))).toBeUndefined();
		expect(readPlainRasterHeader(gif(65535))).toBeUndefined();
		expect(readPlainRasterHeader(gif(10, 20))).toBeUndefined();
		expect(readPlainRasterHeader(file('II*\0', () => undefined))).toBeUndefined();
		expect(readPlainRasterHeader(webp('ALPH', () => undefined))).toBeUndefined();
	});
});
