import { describe, expect, it } from 'vitest';
import { encodeBase64 } from '../digest/base64';
import {
	naturalSizeAtDensity,
	pictureUrlDensity,
	readPictureDensity,
	rememberPictureDensity,
} from './picture-density';
import { encodePng } from './raster-encode';

// Every expectation is what PowerPoint 16 gives the same file (COM AddPicture and Reset Size).

const be16 = (value: number) => [value >> 8, value & 255];
const be32 = (value: number) => [...be16(value >>> 16), ...be16(value & 0xffff)];
const ascii = (text: string) => [...text].map((char) => char.charCodeAt(0));
const segment = (marker: number, body: number[]) => [
	0xff,
	marker,
	...be16(body.length + 2),
	...body,
];
const jpeg = (...segments: number[][]) =>
	Uint8Array.from([0xff, 0xd8, ...segments.flat(), 0xff, 0xda, 0, 2, 0xff, 0xd9, 0, 0]);
const jfif = (unit: number, x: number, y: number) =>
	segment(0xe0, [...ascii('JFIF\0'), 1, 1, unit, ...be16(x), ...be16(y), 0, 0]);

function exif(tags: { x?: number; y?: number; unit?: number; orientation?: number }): number[] {
	const entries = [
		...(tags.orientation === undefined ? [] : [[0x112, 3, tags.orientation]]),
		...(tags.x === undefined ? [] : [[0x11a, 5, tags.x]]),
		...(tags.y === undefined ? [] : [[0x11b, 5, tags.y]]),
		...(tags.unit === undefined ? [] : [[0x128, 3, tags.unit]]),
	];
	let data = 8 + 2 + entries.length * 12 + 4;
	const rationals: number[] = [];
	const directory = entries.flatMap(([tag, type, value]) => {
		if (type === 3) return [...be16(tag!), 0, 3, ...be32(1), ...be16(value!), 0, 0];
		rationals.push(...be32(value!), ...be32(1));
		const at = data;
		data += 8;
		return [...be16(tag!), 0, 5, ...be32(1), ...be32(at)];
	});
	return segment(0xe1, [
		...ascii('Exif\0\0MM\0*'),
		...be32(8),
		...be16(entries.length),
		...directory,
		...be32(0),
		...rationals,
	]);
}

const photoshop = (dpi: number) =>
	segment(0xed, [
		...ascii('Photoshop 3.0\x008BIM'),
		...be16(0x3ed),
		0,
		0,
		...be32(16),
		...be32(dpi * 65536),
		0,
		1,
		0,
		1,
		...be32(dpi * 65536),
		0,
		1,
		0,
		1,
	]);

function png(x: number, y: number, unit = 1): Uint8Array {
	const plain = encodePng(1, 1, new Uint8Array(3));
	const chunk = [...be32(9), ...ascii('pHYs'), ...be32(x), ...be32(y), unit, 0, 0, 0, 0];
	return Uint8Array.from([...plain.subarray(0, 33), ...chunk, ...plain.subarray(33)]);
}

function bmp(x: number, y: number): Uint8Array {
	const bytes = new Uint8Array(54);
	bytes.set(ascii('BM'));
	const view = new DataView(bytes.buffer);
	view.setUint32(14, 40, true);
	view.setInt32(38, x, true);
	view.setInt32(42, y, true);
	return bytes;
}

const dpi = (bytes: Uint8Array) => {
	const { x, y } = readPictureDensity(bytes);
	return [Math.round(x * 100) / 100, Math.round(y * 100) / 100];
};

describe('readPictureDensity', () => {
	it('reads a PNG pHYs chunk and a BMP header, else 96', () => {
		expect(dpi(png(5906, 11811))).toEqual([150.01, 300]);
		expect(dpi(png(5906, 5906, 0))).toEqual([96, 96]);
		expect(dpi(png(0, 5906))).toEqual([96, 96]);
		expect(dpi(bmp(5906, 5906))).toEqual([150.01, 150.01]);
		expect(dpi(bmp(0, 5906))).toEqual([96, 96]);
		expect(dpi(encodePng(1, 1, new Uint8Array(3)))).toEqual([96, 96]);
	});

	it('reads JFIF, Exif tag by tag over it, and Photoshop resolution', () => {
		expect(dpi(jpeg(jfif(1, 150, 300)))).toEqual([150, 300]);
		expect(dpi(jpeg(jfif(2, 59, 59)))).toEqual([149.86, 149.86]);
		expect(dpi(jpeg(jfif(0, 1, 2)))).toEqual([96, 96]);
		expect(dpi(jpeg(exif({ x: 200, y: 400, unit: 2 })))).toEqual([200, 400]);
		expect(dpi(jpeg(exif({ x: 79, y: 79, unit: 3 })))).toEqual([200.66, 200.66]);
		// Without a unit of its own, Exif takes JFIF's; without JFIF it counts for nothing.
		expect(dpi(jpeg(jfif(1, 150, 150), exif({ x: 200, y: 200 })))).toEqual([200, 200]);
		expect(dpi(jpeg(exif({ x: 300, y: 300 })))).toEqual([96, 96]);
		expect(dpi(jpeg(jfif(1, 150, 150), exif({ x: 200, unit: 2 })))).toEqual([200, 150]);
		expect(dpi(jpeg(jfif(1, 150, 150), exif({ x: 200, y: 200, unit: 1 })))).toEqual([96, 96]);
		expect(dpi(jpeg(exif({ x: 200, unit: 2 })))).toEqual([200, 1]);
		// Order does not matter; a zero leaves 96.
		expect(dpi(jpeg(exif({ x: 200, y: 200, unit: 2 }), jfif(1, 150, 150)))).toEqual([200, 200]);
		expect(dpi(jpeg(jfif(1, 150, 150), exif({ x: 0, y: 0, unit: 2 })))).toEqual([96, 96]);
		expect(dpi(jpeg(photoshop(300)))).toEqual([300, 300]);
		expect(dpi(jpeg(photoshop(300), jfif(1, 150, 150)))).toEqual([150, 150]);
		expect(dpi(jpeg(photoshop(300), exif({ x: 200, y: 200, unit: 2 })))).toEqual([200, 200]);
	});

	it('gives the axes as a browser shows a picture Exif turns on its side', () => {
		expect(dpi(jpeg(jfif(1, 150, 300), exif({ orientation: 6 })))).toEqual([300, 150]);
	});

	it('ignores truncated files', () => {
		const file = jpeg(jfif(1, 150, 150), exif({ x: 200, y: 200, unit: 2 }), photoshop(300));
		for (let length = 0; length < file.length; length++)
			expect(() => readPictureDensity(file.subarray(0, length))).not.toThrow();
	});
});

it('reads a data URL, remembers a blob URL, and sizes pixels, up to PowerPoint’s largest', () => {
	const bytes = png(11811, 11811);
	const url = `data:image/png;base64,${encodeBase64(bytes)}`;
	expect(pictureUrlDensity(url).x).toBeCloseTo(300, 1);
	expect(pictureUrlDensity('blob:unknown')).toEqual({ x: 96, y: 96 });
	rememberPictureDensity('blob:known', bytes);
	expect(pictureUrlDensity('blob:known').x).toBeCloseTo(300, 1);
	const size = naturalSizeAtDensity({ width: 600, height: 400 }, pictureUrlDensity(url));
	expect(size.width).toBeCloseTo(192, 1);
	expect(size.height).toBeCloseTo(128, 1);
	expect(naturalSizeAtDensity({ width: 600, height: 400 }, { x: 0.0254, y: 96 }).width).toBe(
		225408,
	);
});
