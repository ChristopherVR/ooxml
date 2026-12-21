// A pattern page fill as a picture, for painters that tile pictures (the PDF export). Apart from
// `page-pattern.ts`, so the editor does not load the PNG writer with it.
import { encodePng } from '../drawingml/raster-encode';
import type { PagePattern } from './page-pattern';

const channels = (hex: string): [number, number, number] => {
	const value = Number.parseInt(hex.slice(1), 16) || 0;
	return [(value >> 16) & 255, (value >> 8) & 255, value & 255];
};

/**
 * The pattern as a PNG of `repeat` by `repeat` tiles, for painters that tile pictures: a larger
 * picture keeps the number of tiles on a page small.
 */
export function pagePatternPng(pattern: PagePattern, repeat = 1): Uint8Array {
	const width = pattern.width * repeat;
	const height = pattern.height * repeat;
	const fg = channels(pattern.foreground);
	const bg = channels(pattern.background);
	const rgb = new Uint8Array(width * height * 3);
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			const on = pattern.mask[(y % pattern.height) * pattern.width + (x % pattern.width)] === '1';
			rgb.set(on ? fg : bg, (y * width + x) * 3);
		}
	return encodePng(width, height, rgb);
}
