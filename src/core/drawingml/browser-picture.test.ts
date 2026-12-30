import { describe, expect, it } from 'vitest';
import { browserDrawablePicture, isTiffPicture } from './browser-picture';
import { decodePng } from './raster-decode';
import { encodePng } from './raster-encode';

/** A 2 by 1 uncompressed RGB TIFF: one red and one green pixel. */
function tiff(little = true): Uint8Array {
	const pixels = [255, 0, 0, 0, 255, 0];
	const tags = [
		[256, 3, 1, 2],
		[257, 3, 1, 1],
		[258, 3, 3, 122],
		[259, 3, 1, 1],
		[262, 3, 1, 2],
		[273, 4, 1, 128],
		[277, 3, 1, 3],
		[278, 3, 1, 1],
		[279, 4, 1, pixels.length],
	];
	const bytes = new Uint8Array(128 + pixels.length);
	const view = new DataView(bytes.buffer);
	view.setUint16(0, little ? 0x4949 : 0x4d4d);
	view.setUint16(2, 42, little);
	view.setUint32(4, 8, little);
	view.setUint16(8, tags.length, little);
	for (const [index, [tag, type, count, value]] of tags.entries()) {
		const at = 10 + index * 12;
		view.setUint16(at, tag!, little);
		view.setUint16(at + 2, type!, little);
		view.setUint32(at + 4, count!, little);
		if (type === 3 && count === 1) view.setUint16(at + 8, value!, little);
		else view.setUint32(at + 8, value!, little);
	}
	view.setUint32(10 + tags.length * 12, 0, little);
	for (const [index, sample] of [8, 8, 8].entries())
		view.setUint16(122 + index * 2, sample, little);
	bytes.set(pixels, 128);
	return bytes;
}

describe('browserDrawablePicture', () => {
	it('converts a TIFF to a PNG with the same pixels', async () => {
		for (const little of [true, false]) {
			const source = tiff(little);
			expect(isTiffPicture(source)).toBe(true);
			const png = await browserDrawablePicture(source);
			expect(png).toBeInstanceOf(Uint8Array);
			const raster = decodePng(png!);
			expect(raster).toMatchObject({ width: 2, height: 1 });
			expect([...raster!.rgb]).toEqual([255, 0, 0, 0, 255, 0]);
		}
	});

	it('converts the same bytes once', () => {
		const source = tiff();
		expect(browserDrawablePicture(source)).toBe(browserDrawablePicture(source));
	});

	it('leaves pictures a browser draws as they are', () => {
		const png = encodePng(1, 1, new Uint8Array([1, 2, 3]));
		expect(browserDrawablePicture(png)).toBeUndefined();
		expect(browserDrawablePicture(new Uint8Array([0xff, 0xd8, 0xff, 0xe0]))).toBeUndefined();
		expect(browserDrawablePicture(new Uint8Array())).toBeUndefined();
	});

	it('gives no PNG for a damaged TIFF, so the view keeps the original', async () => {
		const damaged = tiff().slice(0, 40);
		expect(await browserDrawablePicture(damaged)).toBeUndefined();
	});
});
