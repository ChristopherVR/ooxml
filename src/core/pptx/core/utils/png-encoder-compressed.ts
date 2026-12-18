/**
 * RGBA -> PNG encoder with a DEFLATE-compressed `IDAT` and per-row adaptive
 * scanline filters (None / Sub / Up). `encodePng` (from `@christophervr/ole2`)
 * only emits stored blocks, which is fine for small icon rasters but makes a
 * large picture (a GIF frame in a `.ppt`) many times bigger than necessary.
 *
 * @module png-encoder-compressed
 */

import { pngFile } from '../../../drawingml/raster-encode';
import { zlibDeflate } from './deflate-encode';

/** Filter one RGBA row (None, Sub or Up, whichever has the lowest cost) into `out`. */
function filterRow(
	rgba: Uint8Array,
	y: number,
	stride: number,
	out: Uint8Array,
	outOffset: number,
): void {
	const row = y * stride;
	// Every index below lies inside the row (or the row above), so `?? 0` never applies.
	const left = (i: number): number => (i >= 4 ? (rgba[row + i - 4] ?? 0) : 0);
	const up = (i: number): number => (y > 0 ? (rgba[row - stride + i] ?? 0) : 0);
	const cost = (d: number): number => (d < 128 ? d : 256 - d);
	let none = 0;
	let sub = 0;
	let upCost = 0;
	for (let i = 0; i < stride; i++) {
		const v = rgba[row + i] ?? 0;
		none += cost(v);
		sub += cost((v - left(i)) & 0xff);
		upCost += cost((v - up(i)) & 0xff);
	}
	const type = sub < none && sub <= upCost ? 1 : upCost < none ? 2 : 0;
	out[outOffset] = type;
	for (let i = 0; i < stride; i++) {
		const v = rgba[row + i] ?? 0;
		out[outOffset + 1 + i] =
			type === 0 ? v : type === 1 ? (v - left(i)) & 0xff : (v - up(i)) & 0xff;
	}
}

/** Encode `width * height * 4` RGBA bytes as a PNG with a compressed `IDAT`. */
export function encodeCompressedPng(width: number, height: number, rgba: Uint8Array): Uint8Array {
	if (rgba.length !== width * height * 4) {
		throw new Error(
			`encodeCompressedPng: rgba length ${rgba.length} does not match ${width}x${height}x4`,
		);
	}
	const stride = width * 4;
	const raw = new Uint8Array((stride + 1) * height);
	for (let y = 0; y < height; y++) {
		filterRow(rgba, y, stride, raw, y * (stride + 1));
	}
	return pngFile(width, height, true, zlibDeflate(raw));
}
