import { expect, it } from 'vitest';
import { encodePng } from './raster-encode';
import { rasterPixelDensity } from './raster-density';

const jfif = (unit: number, x: number, y: number) =>
	Uint8Array.of(
		...[0xff, 0xd8, 0xff, 0xe0, 0, 16, 0x4a, 0x46, 0x49, 0x46, 0, 1, 1],
		...[unit, x >> 8, x & 255, y >> 8, y & 255, 0, 0, 0xff, 0xd9],
	);

/** A picture whose `pHYs` chunk (without a right checksum) follows the header. */
function pngWithDensity(perMetre: number, unit = 1): Uint8Array {
	const plain = encodePng(1, 1, new Uint8Array(3));
	const chunk = new Uint8Array(21);
	const view = new DataView(chunk.buffer);
	view.setUint32(0, 9);
	view.setUint32(4, 0x70485973);
	view.setUint32(8, perMetre);
	view.setUint32(12, perMetre);
	view.setUint8(16, unit);
	return Uint8Array.of(...plain.subarray(0, 33), ...chunk, ...plain.subarray(33));
}

it('reads the density of a PNG and a JPEG', () => {
	expect(rasterPixelDensity(pngWithDensity(11_811))!.x).toBeCloseTo(300, 1);
	expect(rasterPixelDensity(jfif(1, 300, 150))).toEqual({ x: 300, y: 150 });
	expect(rasterPixelDensity(jfif(2, 100, 100))).toEqual({ x: 254, y: 254 });
});

it('has none for a picture that states none, or something else', () => {
	expect(rasterPixelDensity(encodePng(1, 1, new Uint8Array(3)))).toBeUndefined();
	// Only an aspect ratio, and a zero.
	expect(rasterPixelDensity(pngWithDensity(11_811, 0))).toBeUndefined();
	expect(rasterPixelDensity(jfif(0, 1, 1))).toBeUndefined();
	expect(rasterPixelDensity(jfif(1, 0, 0))).toBeUndefined();
	expect(rasterPixelDensity(new Uint8Array(40))).toBeUndefined();
	const cut = pngWithDensity(11_811);
	for (let length = 0; length < 50; length++)
		expect(rasterPixelDensity(cut.subarray(0, length))).toBeUndefined();
	// Segments without a length do not run on.
	expect(
		rasterPixelDensity(
			new Uint8Array(4096).fill(0xe1).map((v, i) => (i ? (i % 2 ? 0xd8 : 0xff) : 0xff)),
		),
	).toBeUndefined();
});
