/**
 * Fill textures of our own, drawn by code (no artwork of any application): small PNG tiles that
 * repeat without a seam. Office's texture pictures are its own, so these stand in for the same
 * kinds of surface; a chosen one is saved into the file as an ordinary tiled picture.
 *
 * @module drawingml/textures
 */
import { encodeBase64 } from '../digest/base64';
import { encodePng } from './raster-encode';

/** Side of a tile in pixels. Every noise period divides it, so the tile wraps. */
export const TEXTURE_SIZE = 96;

export const TEXTURE_IDS = [
	'paper',
	'canvas',
	'linen',
	'denim',
	'sand',
	'granite',
	'marble',
	'wood',
] as const;
export type TextureId = (typeof TEXTURE_IDS)[number];

/** A fixed pseudo-random share (0-1) of a lattice point. */
function hash(x: number, y: number, seed: number): number {
	let value = Math.imul(x, 374761393) ^ Math.imul(y, 668265263) ^ Math.imul(seed, 2246822519);
	value = Math.imul(value ^ (value >>> 13), 1274126177);
	return ((value ^ (value >>> 16)) >>> 0) / 4294967296;
}

/** Smooth value noise with a lattice every `cell` pixels, wrapping at the tile's side. */
function noise(x: number, y: number, cell: number, seed: number): number {
	const period = TEXTURE_SIZE / cell;
	const gx = x / cell;
	const gy = y / cell;
	const x0 = Math.floor(gx);
	const y0 = Math.floor(gy);
	const ease = (t: number) => t * t * (3 - 2 * t);
	const tx = ease(gx - x0);
	const ty = ease(gy - y0);
	const at = (ix: number, iy: number) =>
		hash(((ix % period) + period) % period, ((iy % period) + period) % period, seed);
	const top = at(x0, y0) * (1 - tx) + at(x0 + 1, y0) * tx;
	const bottom = at(x0, y0 + 1) * (1 - tx) + at(x0 + 1, y0 + 1) * tx;
	return top * (1 - ty) + bottom * ty;
}

type Rgb = readonly [number, number, number];
interface Texture {
	/** The colour at share 0 and at share 1. */
	low: Rgb;
	high: Rgb;
	share: (x: number, y: number) => number;
}

/** Threads of a woven surface: `step` pixels apart, alternating over and under. */
const weave = (x: number, y: number, step: number, seed: number): number => {
	const over = (Math.floor(x / step) + Math.floor(y / step)) % 2 === 0;
	const across = ((over ? y : x) % step) / step;
	return Math.sin(across * Math.PI) * 0.7 + noise(x, y, 2, seed) * 0.3;
};

const wrapped = (value: number) => value - Math.floor(value);

const TEXTURES: Record<TextureId, Texture> = {
	paper: {
		low: [224, 218, 204],
		high: [250, 247, 238],
		share: (x, y) => noise(x, y, 8, 1) * 0.6 + noise(x, y, 2, 2) * 0.4,
	},
	canvas: {
		low: [186, 164, 128],
		high: [232, 218, 188],
		share: (x, y) => weave(x, y, 4, 3),
	},
	linen: {
		low: [196, 196, 186],
		high: [236, 234, 224],
		share: (x, y) => noise(x * 8, y, 4, 4) * 0.5 + noise(x, y * 8, 4, 5) * 0.5,
	},
	denim: {
		low: [50, 78, 118],
		high: [122, 150, 186],
		share: (x, y) => (((x + y) % 6) / 6) * 0.6 + noise(x, y, 2, 6) * 0.4,
	},
	sand: {
		low: [190, 158, 110],
		high: [236, 212, 164],
		share: (x, y) => hash(x, y, 7) * 0.7 + noise(x, y, 16, 8) * 0.3,
	},
	granite: {
		low: [80, 80, 86],
		high: [208, 204, 204],
		share: (x, y) => noise(x, y, 3, 9) * 0.55 + hash(x, y, 10) * 0.45,
	},
	marble: {
		low: [150, 152, 160],
		high: [244, 243, 240],
		share: (x, y) => {
			const turbulence = noise(x, y, 24, 11) * 0.7 + noise(x, y, 8, 12) * 0.3;
			return Math.sqrt(Math.abs(Math.sin(((x + y) / TEXTURE_SIZE + turbulence) * Math.PI * 2)));
		},
	},
	wood: {
		low: [112, 70, 34],
		high: [190, 136, 80],
		share: (x, y) => {
			const bend = noise(x, y, 32, 13) * 1.2;
			const ring = wrapped((y / TEXTURE_SIZE) * 6 + bend);
			return Math.abs(ring - 0.5) * 1.4 + noise(x, y * 8, 8, 14) * 0.3;
		},
	},
};

/** The RGB samples of a texture's tile. */
export function texturePixels(id: TextureId): Uint8Array {
	const { low, high, share } = TEXTURES[id];
	const rgb = new Uint8Array(TEXTURE_SIZE * TEXTURE_SIZE * 3);
	for (let y = 0; y < TEXTURE_SIZE; y++) {
		for (let x = 0; x < TEXTURE_SIZE; x++) {
			const t = Math.min(1, Math.max(0, share(x, y)));
			for (let channel = 0; channel < 3; channel++) {
				rgb[(y * TEXTURE_SIZE + x) * 3 + channel] = Math.round(
					low[channel]! + (high[channel]! - low[channel]!) * t,
				);
			}
		}
	}
	return rgb;
}

const cache = new Map<TextureId, string>();

/** The tile as a PNG `data:` URL. */
export function textureDataUrl(id: TextureId): string {
	let url = cache.get(id);
	if (!url) {
		const png = encodePng(TEXTURE_SIZE, TEXTURE_SIZE, texturePixels(id));
		url = `data:image/png;base64,${encodeBase64(png)}`;
		cache.set(id, url);
	}
	return url;
}
