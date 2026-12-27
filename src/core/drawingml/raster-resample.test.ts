import { describe, expect, it, vi } from 'vitest';
import { zlibSync } from 'fflate';
import { crc32 } from '../digest/crc32';
import { decodePng, pngChunks } from './raster-decode';
import { encodePng } from './raster-encode';
import { inspectRasterImage } from './raster-image';
import { uprightRaster } from './raster-metadata';
import { compressRasterImage, encodeJpeg, resampleRaster } from './raster-resample';

function noise(width: number, height: number): Uint8Array {
	const rgb = new Uint8Array(width * height * 3);
	let seed = 7;
	for (let i = 0; i < rgb.length; i++) {
		seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
		rgb[i] = seed >>> 24;
	}
	return rgb;
}
const bytesOf = (text: string) => Uint8Array.from(text, (char) => char.charCodeAt(0));
function join(...parts: Uint8Array[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) {
		out.set(part, at);
		at += part.length;
	}
	return out;
}
function segment(marker: number, data: Uint8Array): Uint8Array {
	const size = data.length + 2;
	return join(Uint8Array.of(0xff, marker, size >> 8, size & 255), data);
}
/** `jpeg` with `segments` after its start marker. */
const withSegments = (jpeg: Uint8Array, ...segments: Uint8Array[]) =>
	join(jpeg.subarray(0, 2), ...segments, jpeg.subarray(2));
function exif(orientation: number, big = false): Uint8Array {
	const tiff = new DataView(new ArrayBuffer(26));
	tiff.setUint16(0, big ? 0x4d4d : 0x4949);
	tiff.setUint16(2, 42, !big);
	tiff.setUint32(4, 8, !big);
	tiff.setUint16(8, 1, !big);
	tiff.setUint16(10, 0x112, !big);
	tiff.setUint16(12, 3, !big);
	tiff.setUint32(14, 1, !big);
	tiff.setUint16(18, orientation, !big);
	return segment(0xe1, join(bytesOf('Exif\0\0'), new Uint8Array(tiff.buffer)));
}
/** A colour profile of `size` bytes for `space`, recognisable by its last bytes. */
function profile(space: string, size = 200): Uint8Array {
	const out = new Uint8Array(size);
	new DataView(out.buffer).setUint32(0, size);
	out.set(bytesOf(space), 16);
	out.set(bytesOf('acsp'), 36);
	out.set(bytesOf('END!'), size - 4);
	return out;
}
const iccSegment = (data: Uint8Array, index = 1, count = 1) =>
	segment(0xe2, join(bytesOf('ICC_PROFILE\0'), Uint8Array.of(index, count), data));
/** The marker segments of a JPEG before its first scan. */
function segments(jpeg: Uint8Array): { marker: number; data: Uint8Array }[] {
	const out = [];
	for (let at = 2; jpeg[at + 1] !== 0xda;) {
		const size = (jpeg[at + 2]! << 8) | jpeg[at + 3]!;
		out.push({ marker: jpeg[at + 1]!, data: jpeg.subarray(at + 4, at + 2 + size) });
		at += 2 + size;
	}
	return out;
}
const profileOf = (jpeg: Uint8Array) =>
	join(
		...segments(jpeg).flatMap(({ marker, data }) =>
			marker === 0xe2 && String.fromCharCode(...data.subarray(0, 11)) === 'ICC_PROFILE'
				? [data.subarray(14)]
				: [],
		),
	);
/** The orientation a JPEG's Exif segment gives, whichever byte order it has. */
function orientationOf(jpeg: Uint8Array): number | undefined {
	const found = segments(jpeg).find(({ marker }) => marker === 0xe1);
	if (!found) return undefined;
	const tiff = found.data.subarray(6);
	const view = new DataView(tiff.buffer, tiff.byteOffset, tiff.byteLength);
	return view.getUint16(18, view.getUint16(0) === 0x4949);
}
function pngWith(png: Uint8Array, type: string, data: Uint8Array): Uint8Array {
	const chunk = new Uint8Array(12 + data.length);
	const view = new DataView(chunk.buffer);
	view.setUint32(0, data.length);
	chunk.set(bytesOf(type), 4);
	chunk.set(data, 8);
	view.setUint32(8 + data.length, (crc32(chunk.subarray(4, 8 + data.length)) ^ 0xffffffff) >>> 0);
	return join(png.subarray(0, 33), chunk, png.subarray(33));
}
const iccp = (data: Uint8Array) => join(bytesOf('p\0\0'), zlibSync(data));
const half = { maxWidthPx: 40, maxHeightPx: 40, keepFormat: true };

describe('resampling', () => {
	it('weighs colour by opacity, so a transparent edge does not darken', () => {
		// Opaque red beside transparent pixels stored as black, as most programs write them.
		const { raster } = resampleRaster(
			{
				width: 2,
				height: 1,
				rgb: Uint8Array.of(255, 0, 0, 0, 0, 0),
				alpha: Uint8Array.of(255, 0),
			},
			1,
			1,
		);
		expect([...raster.rgb]).toEqual([255, 0, 0]);
		expect([...raster.alpha!]).toEqual([128]);
		const clear = resampleRaster(
			{ width: 2, height: 1, rgb: new Uint8Array(6).fill(9), alpha: new Uint8Array(2) },
			1,
			1,
		);
		expect([...clear.raster.alpha!]).toEqual([0]);
	});

	it('deletes a crop that leaves one per cent or less', () => {
		const raster = { width: 1000, height: 10, rgb: new Uint8Array(30000) };
		const out = resampleRaster(raster, Infinity, Infinity, [0.995, 0, 0, 0], true);
		expect(out).toMatchObject({ deletedCrop: true, raster: { width: 5, height: 10 } });
		expect(resampleRaster(raster, 10, 10, [0.5, 0, 0.5, 0], true).deletedCrop).toBe(false);
	});
});

describe('what a compressed picture keeps', () => {
	it('keeps the orientation of a photo, and its stored pixels in their order', async () => {
		const photo = await encodeJpeg(160, 80, noise(160, 80), 0.9);
		for (const big of [false, true]) {
			const out = await compressRasterImage(withSegments(photo, exif(6, big)), 'image/jpeg', half);
			if (out.status !== 'compressed') throw new Error(out.reason);
			expect(orientationOf(out.bytes)).toBe(6);
			expect(inspectRasterImage(out.bytes)).toMatchObject({ pixelWidth: 40, pixelHeight: 20 });
		}
		const plain = await compressRasterImage(photo, 'image/jpeg', half);
		expect(plain.status === 'compressed' && orientationOf(plain.bytes)).toBe(undefined);
	});

	it('keeps the orientation of a PNG', async () => {
		const tiff = exif(8).subarray(10);
		const png = pngWith(encodePng(160, 80, noise(160, 80)), 'eXIf', tiff);
		const out = await compressRasterImage(png, 'image/png', half);
		if (out.status !== 'compressed') throw new Error(out.reason);
		expect(pngChunks(out.bytes).find(({ type }) => type === 'eXIf')?.data[18]).toBe(8);
	});

	it('turns stored pixels the way each orientation is shown', () => {
		const shown = (width: number, height: number, orientation: number) => {
			const out = uprightRaster(
				{ width, height, rgb: Uint8Array.of(1, 1, 1, 2, 2, 2), alpha: Uint8Array.of(1, 2) },
				orientation,
			);
			expect([...out.alpha!]).toEqual([out.rgb[0], out.rgb[3]]);
			return `${out.width}x${out.height} ${out.rgb[0]}${out.rgb[3]}`;
		};
		// Two pixels side by side, then two above each other.
		expect([2, 3, 4, 5, 6, 7, 8].map((orientation) => shown(2, 1, orientation))).toEqual([
			...['2x1 21', '2x1 21', '2x1 12'],
			...['1x2 12', '1x2 12', '1x2 21', '1x2 21'],
		]);
		expect([2, 3, 4, 5, 6, 7, 8].map((orientation) => shown(1, 2, orientation))).toEqual([
			...['1x2 12', '1x2 21', '1x2 21'],
			...['2x1 12', '2x1 21', '2x1 21', '2x1 12'],
		]);
	});

	it('cuts what a turned picture shows as cropped, and leaves no hidden pixels', async () => {
		// Red above blue as stored; orientation 6 shows red on the right.
		const rgb = new Uint8Array(160 * 80 * 3);
		for (let at = 0; at < rgb.length; at += 3) rgb[at < rgb.length / 2 ? at : at + 2] = 255;
		const png = pngWith(encodePng(160, 80, rgb), 'eXIf', exif(6).subarray(10));
		const out = await compressRasterImage(png, 'image/png', {
			maxWidthPx: 1000,
			maxHeightPx: 1000,
			keepFormat: true,
			allowLarger: true,
			crop: [0.5, 0, 0, 0],
			deleteCrop: true,
		});
		if (out.status !== 'compressed') throw new Error(out.reason);
		expect(out).toMatchObject({ deletedCrop: true, width: 40, height: 160 });
		expect(pngChunks(out.bytes).some(({ type }) => type === 'eXIf')).toBe(false);
		const left = decodePng(out.bytes)!.rgb;
		expect(left.every((value, at) => value === (at % 3 ? 0 : 255))).toBe(true);
	});

	it('keeps the colour profile of a JPEG, also one in several segments', async () => {
		const photo = await encodeJpeg(160, 80, noise(160, 80), 0.9);
		const colours = profile('RGB ');
		const parts = [
			iccSegment(colours.subarray(0, 90), 1, 2),
			iccSegment(colours.subarray(90), 2, 2),
		];
		const out = await compressRasterImage(withSegments(photo, ...parts), 'image/jpeg', half);
		if (out.status !== 'compressed') throw new Error(out.reason);
		expect(profileOf(out.bytes)).toEqual(colours);
		expect(inspectRasterImage(out.bytes).pixelWidth).toBe(40);
	});

	it('keeps the colour profile of a PNG, and gives it to a JPEG made from one', async () => {
		const colours = profile('RGB ', 70_000);
		const png = pngWith(encodePng(160, 80, noise(160, 80)), 'iCCP', iccp(colours));
		const kept = await compressRasterImage(png, 'image/png', { ...half, allowLarger: true });
		if (kept.status !== 'compressed') throw new Error(kept.reason);
		const chunk = pngChunks(kept.bytes).find(({ type }) => type === 'iCCP');
		expect(chunk?.data).toEqual(iccp(colours));
		expect(inspectRasterImage(kept.bytes).pixelWidth).toBe(40);
		const jpeg = await compressRasterImage(png, 'image/png', {
			maxWidthPx: 40,
			maxHeightPx: 40,
			allowLarger: true,
		});
		if (jpeg.status !== 'compressed') throw new Error(jpeg.reason);
		expect(jpeg.mimeType).toBe('image/jpeg');
		expect(profileOf(jpeg.bytes)).toEqual(colours);
	});

	it('leaves a picture alone whose profile is for other colours than the result has', async () => {
		const photo = await encodeJpeg(160, 80, noise(160, 80), 0.9);
		const skipped = { status: 'skipped', reason: 'color-profile' };
		for (const space of ['CMYK', 'GRAY'])
			expect(
				await compressRasterImage(
					withSegments(photo, iccSegment(profile(space))),
					'image/jpeg',
					half,
				),
			).toEqual(skipped);
		const png = encodePng(160, 80, noise(160, 80));
		expect(
			await compressRasterImage(pngWith(png, 'iCCP', iccp(profile('GRAY'))), 'image/png', half),
		).toEqual(skipped);
		// A profile that does not unpack, or a set of segments with one missing.
		expect(
			await compressRasterImage(pngWith(png, 'iCCP', bytesOf('p\0\0junk')), 'image/png', half),
		).toEqual(skipped);
		expect(
			await compressRasterImage(
				withSegments(photo, iccSegment(profile('RGB '), 1, 2)),
				'image/jpeg',
				half,
			),
		).toEqual(skipped);
	});

	it('writes a JPEG where there is no Buffer, as in a browser', async () => {
		const expected = await encodeJpeg(16, 8, noise(16, 8), 0.9);
		vi.stubGlobal('Buffer', undefined);
		try {
			expect(await encodeJpeg(16, 8, noise(16, 8), 0.9)).toEqual(expected);
			expect(globalThis.Buffer).toBeUndefined();
		} finally {
			vi.unstubAllGlobals();
		}
	});

	it('does not store a picture again that has no pixels to lose', async () => {
		const photo = await encodeJpeg(40, 20, noise(40, 20), 1);
		expect(await compressRasterImage(photo, 'image/jpeg', half)).toEqual({
			status: 'skipped',
			reason: 'not-smaller',
		});
	});

	it('reads 16-bit and palette PNG, and keeps the transparency of a palette', async () => {
		const header = (depth: number, color: number) => {
			const data = new Uint8Array(13);
			const view = new DataView(data.buffer);
			view.setUint32(0, 80);
			view.setUint32(4, 80);
			data.set([depth, color], 8);
			return data;
		};
		const make = (head: Uint8Array, raw: Uint8Array, ...extra: [string, Uint8Array][]) => {
			const empty = encodePng(1, 1, new Uint8Array(3));
			const chunks: [string, Uint8Array][] = [
				['IHDR', head],
				...extra,
				['IDAT', zlibSync(raw)],
				['IEND', new Uint8Array()],
			];
			let out = empty.subarray(0, 8);
			for (const [type, data] of chunks) {
				const one = pngWith(new Uint8Array(33), type, data).subarray(33);
				out = join(out, one);
			}
			return out;
		};
		const deep = new Uint8Array((80 * 6 + 1) * 80);
		const bytes = noise(80, 160);
		for (let y = 0; y < 80; y++) deep.set(bytes.subarray(y * 480, (y + 1) * 480), y * 481 + 1);
		const wide = await compressRasterImage(make(header(16, 2), deep), 'image/png', half);
		expect(wide).toMatchObject({ status: 'compressed', mimeType: 'image/png', width: 40 });
		const indexed = new Uint8Array(81 * 80);
		for (let i = 0; i < indexed.length; i++) indexed[i] = i % 81 ? i % 2 : 0;
		const palette = make(
			header(8, 3),
			indexed,
			['PLTE', Uint8Array.of(200, 10, 10, 0, 0, 0)],
			['tRNS', Uint8Array.of(255, 0)],
		);
		const out = await compressRasterImage(palette, 'image/png', { ...half, allowLarger: true });
		if (out.status !== 'compressed') throw new Error(out.reason);
		const pixels = decodePng(out.bytes)!;
		expect(pixels.alpha?.some((value) => value < 255)).toBe(true);
		expect([...pixels.rgb.subarray(0, 3)]).toEqual([200, 10, 10]);
	});

	it('refuses a header that claims more pixels than it may have, before decoding it', async () => {
		const png = encodePng(4, 4, noise(4, 4));
		const bomb = png.slice();
		const view = new DataView(bomb.buffer);
		view.setUint32(16, 100_000);
		view.setUint32(20, 100_000);
		view.setUint32(29, (crc32(bomb.subarray(12, 29)) ^ 0xffffffff) >>> 0);
		const codec = { decode: () => Promise.reject(new Error('must not be asked')) };
		expect(await compressRasterImage(bomb, 'image/png', { ...half, codec })).toEqual({
			status: 'skipped',
			reason: 'over-limit',
		});
	});

	it('falls back to its own codec when the host codec fails or turns the picture', async () => {
		const photo = await encodeJpeg(160, 80, noise(160, 80), 0.9);
		const failing = {
			decode: () => Promise.reject(new Error('decode')),
			encode: () => Promise.reject(new Error('encode')),
		};
		const out = await compressRasterImage(photo, 'image/jpeg', { ...half, codec: failing });
		expect(out).toMatchObject({ status: 'compressed', width: 40, height: 20 });
		const turned = { decode: () => ({ width: 80, height: 160, rgb: noise(80, 160) }) };
		expect(
			await compressRasterImage(photo, 'image/jpeg', { ...half, codec: turned }),
		).toMatchObject({ width: 40, height: 20 });
	});
});
