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
