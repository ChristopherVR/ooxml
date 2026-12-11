import { encode as encodeJpeg } from 'jpeg-js';
import { describe, expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { openPdf, type PdfPageImage } from './index';
import { simplePdf, stream } from './test-support/build';

const SIZE = 16;

/** A SIZE x SIZE JPEG of one colour (RGB, or grey with `gray`). */
function jpeg(color: [number, number, number]): Uint8Array {
	const data = new Uint8Array(SIZE * SIZE * 4);
	for (let index = 0; index < SIZE * SIZE; index++) data.set([...color, 255], index * 4);
	return new Uint8Array(encodeJpeg({ data, width: SIZE, height: SIZE }, 95).data);
}

/** A disc on a square plane of `size` samples, 255 inside and 0 outside. */
function disc(size: number): Uint8Array {
	const plane = new Uint8Array(size * size);
	const centre = size / 2;
	for (let y = 0; y < size; y++)
		for (let x = 0; x < size; x++)
			plane[y * size + x] =
				(x + 0.5 - centre) ** 2 + (y + 0.5 - centre) ** 2 < (size * 0.4) ** 2 ? 255 : 0;
	return plane;
}

/** The first picture of a page that draws a DCT image (object 6) with `mask` as object 7. */
async function picture(
	imageDict: string,
	data: Uint8Array | string,
	mask?: { dict: string; data: Uint8Array | string },
): Promise<PdfPageImage> {
	const objects = [
		stream(`/Type /XObject /Subtype /Image /Filter /DCTDecode ${imageDict}`, data, true),
	];
	if (mask) objects.push(stream(`/Type /XObject /Subtype /Image ${mask.dict}`, mask.data));
	const reader = await openPdf(
		simplePdf('q 150 0 0 150 72 500 cm /Im Do Q', {
			resources: '/XObject << /Im 6 0 R >>',
			objects,
		}),
	);
	return (await reader.page(0)).images[0]!;
}

const rgbDict = `/Width ${SIZE} /Height ${SIZE} /ColorSpace /DeviceRGB /BitsPerComponent 8`;
const softMask = (size: number, extra = '') => ({
	dict: `/Width ${size} /Height ${size} /ColorSpace /DeviceGray /BitsPerComponent 8 ${extra}`,
	data: disc(size),
});

describe('DCT images with a mask (#1099)', () => {
	it('combines a JPEG and its soft mask into a PNG with that mask as alpha', async () => {
		const image = await picture(`${rgbDict} /SMask 7 0 R`, jpeg([200, 0, 0]), softMask(SIZE));
		expect(image.format).toBe('png');
		const { rgb, alpha } = decodePng(image.data!)!;
		expect([...alpha!]).toEqual([...disc(SIZE)]);
		const centre = ((SIZE / 2) * SIZE + SIZE / 2) * 3;
		expect(rgb[centre]).toBeGreaterThan(180);
		expect(rgb[centre + 1]).toBeLessThan(30);
	});

	it('scales a soft mask of another size to the picture', async () => {
		const image = await picture(`${rgbDict} /SMask 7 0 R`, jpeg([0, 0, 0]), softMask(SIZE * 4));
		const { alpha } = decodePng(image.data!)!;
		expect(alpha![0]).toBe(0);
		expect(alpha![(SIZE / 2) * SIZE + SIZE / 2]).toBe(255);
	});

	it('uses a stencil /Mask stream on a grey JPEG', async () => {
		const bits = new Uint8Array(SIZE * (SIZE / 8));
		// The left half of each row is 0 (painted), the right half 1 (masked out).
		for (let y = 0; y < SIZE; y++) bits[y * (SIZE / 8) + 1] = 0xff;
		const image = await picture(
			`/Width ${SIZE} /Height ${SIZE} /ColorSpace /DeviceGray /BitsPerComponent 8 /Mask 7 0 R`,
			jpeg([128, 128, 128]),
			{ dict: `/Width ${SIZE} /Height ${SIZE} /ImageMask true /BitsPerComponent 1`, data: bits },
		);
		expect(image.format).toBe('png');
		const { alpha } = decodePng(image.data!)!;
		expect(alpha![0]).toBe(255);
		expect(alpha![SIZE - 1]).toBe(0);
	});

	it('undoes a soft mask matte colour', async () => {
		// Premultiplied on white: half-covered black reads as mid grey.
		const mask = {
			dict: `/Width ${SIZE} /Height ${SIZE} /ColorSpace /DeviceGray /BitsPerComponent 8 /Matte [1 1 1]`,
			data: new Uint8Array(SIZE * SIZE).fill(128),
		};
		const image = await picture(`${rgbDict} /SMask 7 0 R`, jpeg([128, 128, 128]), mask);
		const { rgb } = decodePng(image.data!)!;
		expect(rgb[0]).toBeLessThan(10);
	});

	it('keeps an unmasked JPEG as it is', async () => {
		const bytes = jpeg([0, 0, 200]);
		expect(await picture(rgbDict, bytes)).toMatchObject({ format: 'jpeg', data: bytes });
	});

	it('keeps the JPEG when it is damaged, another size or the mask is unreadable', async () => {
		const damaged = jpeg([0, 0, 0]).subarray(0, 200);
		expect((await picture(`${rgbDict} /SMask 7 0 R`, damaged, softMask(SIZE))).format).toBe('jpeg');
		const resized = await picture(
			`/Width ${SIZE * 2} /Height ${SIZE * 2} /ColorSpace /DeviceRGB /BitsPerComponent 8 /SMask 7 0 R`,
			jpeg([0, 0, 0]),
			softMask(SIZE),
		);
		expect(resized.format).toBe('jpeg');
		const unreadable = await picture(`${rgbDict} /SMask 7 0 R`, jpeg([0, 0, 0]), {
			dict: '/Width 0 /Height 4 /ColorSpace /DeviceGray /BitsPerComponent 8',
			data: 'xx',
		});
		expect(unreadable.format).toBe('jpeg');
	});

	it('does not decode a masked JPEG beyond the raster pixel limit', async () => {
		// The dictionary claims 5000 x 5000 (25 million pixels): kept as the JPEG, never decoded.
		const image = await picture(
			'/Width 5000 /Height 5000 /ColorSpace /DeviceRGB /BitsPerComponent 8 /SMask 7 0 R',
			jpeg([0, 0, 0]),
			softMask(SIZE),
		);
		expect(image.format).toBe('jpeg');
	});
});
