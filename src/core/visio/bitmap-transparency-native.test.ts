import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { visioBitmapToPng } from './bitmap-picture';
import { parseVsdx } from './parser';
import native from './__fixtures__/bitmap-transparency-native.json';

const POINTS = { corner: [0, 0], ring: [7, 1], centre: [7, 7] } as const;

it('shows stored bitmaps with the transparency Visio gives them', async () => {
	const url = new URL('./__fixtures__/bitmap-transparency-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	for (const [name, visio] of Object.entries(native)) {
		const image = pages[0]!.shapes.find((shape) => shape.nameU === name)!.image!;
		expect(image, name).toMatchObject({ mimeType: 'image/png', sourceMimeType: 'image/bmp' });
		const { width, rgb, alpha } = decodePng(image.bytes)!;
		const pixel = ([x, y]: readonly [number, number]) => {
			const at = y * width + x;
			const opacity = alpha?.[at] ?? 255;
			return opacity ? [...rgb.subarray(at * 3, at * 3 + 3), opacity] : 'transparent';
		};
		const ours = Object.entries(POINTS).map(([point, at]) => [point, pixel(at)]);
		expect(Object.fromEntries(ours), name).toEqual(visio);
	}
});

/** One pixel of BGRA 30, 120, 230, 90 behind a header of `size` bytes. */
function pixel(size: number, compression: number, masks: number[]): Uint8Array {
	const extra = size === 40 ? masks.length * 4 : 0;
	const bytes = new Uint8Array(14 + size + extra + 4);
	const view = new DataView(bytes.buffer);
	bytes.set([0x42, 0x4d]);
	view.setUint32(2, bytes.length, true);
	view.setUint32(10, bytes.length - 4, true);
	view.setUint32(14, size, true);
	view.setInt32(18, 1, true);
	view.setInt32(22, 1, true);
	view.setUint16(26, 1, true);
	view.setUint16(28, 32, true);
	view.setUint32(30, compression, true);
	masks.forEach((mask, index) => view.setUint32(54 + index * 4, mask, true));
	bytes.set([30, 120, 230, 90], bytes.length - 4);
	return bytes;
}

it('reads the fourth byte as Visio does for every version of the header', () => {
	const rgb = [0xff0000, 0xff00, 0xff];
	const opacity = (bytes: Uint8Array) => {
		const png = decodePng(visioBitmapToPng(bytes)!.bytes)!;
		expect([...png.rgb]).toEqual([230, 120, 30]);
		return png.alpha?.[0] ?? 255;
	};
	// Measured in Visio 16: without colour masks the byte is the opacity, whatever the version.
	for (const size of [40, 108, 124]) {
		expect(opacity(pixel(size, 0, [])), `${size}`).toBe(90);
		expect(opacity(pixel(size, 3, rgb)), `${size} masks`).toBe(255);
	}
	expect(opacity(pixel(108, 0, [...rgb, 0xff000000]))).toBe(90);
	// Visio shows nothing for these; the file asks for the opacity.
	expect(opacity(pixel(124, 3, [...rgb, 0xff000000]))).toBe(90);
});

it('keeps a large flat bitmap as a small picture', () => {
	const side = 2400;
	const bytes = new Uint8Array(54 + side * side * 4).fill(255);
	const view = new DataView(bytes.buffer);
	bytes.set([0x42, 0x4d]);
	view.setUint32(2, bytes.length, true);
	view.setUint32(10, 54, true);
	view.setUint32(14, 40, true);
	view.setInt32(18, side, true);
	view.setInt32(22, side, true);
	view.setUint16(26, 1, true);
	view.setUint16(28, 32, true);
	view.setUint32(30, 0, true);
	view.setUint32(46, 0, true);
	const png = visioBitmapToPng(bytes)!;
	expect([png.pixelWidth, png.pixelHeight]).toEqual([side, side]);
	expect(png.bytes.length).toBeLessThan(200_000);
	expect(visioBitmapToPng(bytes.subarray(0, 1000))).toBeUndefined();
});
