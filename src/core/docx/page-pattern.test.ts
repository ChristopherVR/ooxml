import { describe, expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { encodePng } from '../drawingml/raster-encode';
import { pagePatternSvg, readPagePattern } from './page-pattern';
import { pagePatternPng } from './page-pattern-png';

// Word's pattern page backgrounds: a small two-tone bitmap painted in the fill's two colours.
const BLACK = [0, 0, 0];
const WHITE = [255, 255, 255];

/** A `width` by `height` PNG whose pixels are black where `on` says so, else white. */
const png = (width: number, height: number, on: (x: number, y: number) => boolean) => {
	const rgb = new Uint8Array(width * height * 3);
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) rgb.set(on(x, y) ? BLACK : WHITE, (y * width + x) * 3);
	return encodePng(width, height, rgb);
};

/** A 2 by 1 bottom-up 24-bit BMP: a black pixel then a white one. */
function bmp(): Uint8Array {
	const bytes = new Uint8Array(54 + 8);
	const view = new DataView(bytes.buffer);
	bytes.set([0x42, 0x4d]);
	view.setUint32(2, bytes.length, true);
	view.setUint32(10, 54, true);
	view.setUint32(14, 40, true);
	view.setInt32(18, 2, true);
	view.setInt32(22, 1, true);
	view.setUint16(26, 1, true);
	view.setUint16(28, 24, true);
	bytes.set([0, 0, 0, 255, 255, 255], 54);
	return bytes;
}

describe('page pattern', () => {
	it('reads the dark pixels of a pattern bitmap as the foreground', () => {
		const pattern = readPagePattern(
			png(8, 8, (x, y) => x === y),
			'#C00000',
			'#FFC000',
		);
		expect(pattern).toMatchObject({
			kind: 'pattern',
			foreground: '#C00000',
			background: '#FFC000',
			width: 8,
			height: 8,
		});
		expect(pattern?.mask.slice(0, 16)).toBe('1000000001000000');
		expect(readPagePattern(bmp(), '#000000', '#FFFFFF')?.mask).toBe('10');
	});

	it('refuses a picture larger than a pattern tile or one it cannot read', () => {
		expect(
			readPagePattern(
				png(65, 8, () => true),
				'#000000',
				'#FFFFFF',
			),
		).toBeUndefined();
		const gif = new Uint8Array(32);
		gif.set([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0xe8, 0x03, 0xe8, 0x03]);
		expect(readPagePattern(gif, '#000000', '#FFFFFF')).toBeUndefined();
		expect(readPagePattern(new Uint8Array([1, 2, 3]), '#000000', '#FFFFFF')).toBeUndefined();
	});

	it('draws a tile as the background with the foreground runs over it', () => {
		const pattern = readPagePattern(
			png(4, 2, (x, y) => y === 0 && x < 2),
			'#C00000',
			'#FFC000',
		)!;
		const svg = pagePatternSvg(pattern);
		expect(svg).toContain('width="4" height="2"');
		expect(svg).toContain('<rect width="4" height="2" fill="#FFC000"/>');
		expect(svg).toContain('<path d="M0 0h2v1h-2z" fill="#C00000"/>');
	});

	it('repeats the tile into a larger picture in the two colours', () => {
		const pattern = readPagePattern(
			png(2, 2, (x, y) => x === 0 && y === 0),
			'#FF0000',
			'#0000FF',
		)!;
		const picture = decodePng(pagePatternPng(pattern, 3))!;
		expect([picture.width, picture.height]).toEqual([6, 6]);
		const pixel = (x: number, y: number) => [
			...picture.rgb.slice((y * 6 + x) * 3, (y * 6 + x) * 3 + 3),
		];
		expect(pixel(0, 0)).toEqual([255, 0, 0]);
		expect(pixel(2, 4)).toEqual([255, 0, 0]);
		expect(pixel(1, 0)).toEqual([0, 0, 255]);
	});
});
