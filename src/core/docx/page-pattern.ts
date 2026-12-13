/**
 * Pattern page backgrounds (Design > Page Color > Fill Effects > Pattern). Word writes them as
 * `v:fill type="pattern"` with a small two-tone bitmap (8 by 8 pixels for its own patterns) and
 * paints it in the fill's two colours: the bitmap's dark pixels in the foreground colour
 * (`v:background/@fillcolor`), its light pixels in the background colour (`v:fill/@color2`).
 * The bitmap is read once into a mask, so painters need neither the picture nor a decoder.
 */
import { decodeBmp } from '../drawingml/bmp-inspection';
import { decodeGifFirstFrame } from '../drawingml/gif-decode';
import { decodePng } from '../drawingml/raster-decode';
import { encodePng } from '../drawingml/raster-encode';

/** A pattern page fill: its colours (`#RRGGBB`) and the bitmap as a mask, row by row. */
export interface PagePattern {
	kind: 'pattern';
	foreground: string;
	background: string;
	width: number;
	height: number;
	/** `width * height` characters, row-major: `1` for a foreground pixel, `0` for background. */
	mask: string;
}

/** Pattern bitmaps are tiny; anything larger is not a pattern Word could have written. */
const MAX_SIDE = 64;
const LIMITS = {
	maxImageBytes: 64 * 1024,
	maxPixels: MAX_SIDE * MAX_SIDE,
	maxDimension: MAX_SIDE,
};

interface Pixels {
	width: number;
	height: number;
	/** The pixel at `index`: luminance 0..255 and alpha 0..255. */
	at(index: number): [number, number];
}

const luminance = (r: number, g: number, b: number) => 0.299 * r + 0.587 * g + 0.114 * b;

function decode(bytes: Uint8Array): Pixels | undefined {
	if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
		// The GIF decoder allocates the logical screen: check its size first.
		const width = (bytes[6] ?? 0) | ((bytes[7] ?? 0) << 8);
		const height = (bytes[8] ?? 0) | ((bytes[9] ?? 0) << 8);
		if (!width || !height || width > MAX_SIDE || height > MAX_SIDE) return undefined;
		const gif = decodeGifFirstFrame(bytes);
		if (!gif) return undefined;
		const { rgba } = gif;
		return {
			width: gif.width,
			height: gif.height,
			at: (i) => [luminance(rgba[i * 4]!, rgba[i * 4 + 1]!, rgba[i * 4 + 2]!), rgba[i * 4 + 3]!],
		};
	}
	const raster =
		bytes[0] === 0x42 && bytes[1] === 0x4d ? decodeBmp(bytes, LIMITS) : decodePng(bytes, LIMITS);
	if (!raster) return undefined;
	const { rgb, alpha } = raster;
	return {
		width: raster.width,
		height: raster.height,
		at: (i) => [luminance(rgb[i * 3]!, rgb[i * 3 + 1]!, rgb[i * 3 + 2]!), alpha?.[i] ?? 255],
	};
}

/**
 * Reads a pattern bitmap (PNG, GIF or BMP) into a pattern fill: dark pixels take `foreground`,
 * light and transparent ones `background`. Undefined for a picture that cannot be read or is
 * larger than a pattern tile.
 */
export function readPagePattern(
	bytes: Uint8Array,
	foreground: string,
	background: string,
): PagePattern | undefined {
	let pixels: Pixels | undefined;
	try {
		pixels = decode(bytes);
	} catch {
		return undefined;
	}
	if (!pixels || pixels.width > MAX_SIDE || pixels.height > MAX_SIDE) return undefined;
	let mask = '';
	for (let i = 0; i < pixels.width * pixels.height; i++) {
		const [light, alpha] = pixels.at(i);
		mask += alpha >= 128 && light < 128 ? '1' : '0';
	}
	return {
		kind: 'pattern',
		foreground,
		background,
		width: pixels.width,
		height: pixels.height,
		mask,
	};
}

/** One tile of the pattern as a standalone SVG, one user unit per bitmap pixel. */
export function pagePatternSvg(pattern: PagePattern): string {
	const { width, height, mask } = pattern;
	let runs = '';
	for (let y = 0; y < height; y++) {
		for (let x = 0; x < width;) {
			if (mask[y * width + x] !== '1') {
				x++;
				continue;
			}
			const start = x;
			while (x < width && mask[y * width + x] === '1') x++;
			runs += `M${start} ${y}h${x - start}v1h${start - x}z`;
		}
	}
	return (
		`<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" ` +
		`viewBox="0 0 ${width} ${height}" shape-rendering="crispEdges">` +
		`<rect width="${width}" height="${height}" fill="${pattern.background}"/>` +
		(runs ? `<path d="${runs}" fill="${pattern.foreground}"/>` : '') +
		'</svg>'
	);
}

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
