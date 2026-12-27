// The Denoise, Blur and Sharpen cells of a picture as Visio 16 applies them to its pixels. The
// weights are fitted to Visio's PNG export: `__fixtures__/picture-adjust-native.md`.
import type { VisioImage } from './model';

// What the filter worker needs to read a picture, so that it loads this module only.
export { decodePng } from '../drawingml/raster-decode';
export { jpegScansTooOften } from '../drawingml/jpeg-raster';

/** The cells of a picture that change its pixels, as they are in `VisioImage`. */
export type VisioPictureFilter = Pick<VisioImage, 'blur' | 'sharpen' | 'denoise'>;

/** Visio reduces a larger picture to about this many pixels before it filters it. */
export const VISIO_FILTER_PIXELS = 5_000_000;

/** Weights over one row or column, the first at `first` pixels from the one they are for. */
interface Kernel {
	weights: number[];
	first: number;
}

/**
 * Half a bell curve in whole numbers, longest at a strength near 0.85. Its peak is at one end, so
 * the picture also moves by up to seven pixels, to the right and up.
 */
function blurKernel(strength: number): Kernel {
	const weights: number[] = [];
	for (;;) {
		const at = weights.length;
		const weight = Math.round(
			(26 - 25 * strength) * Math.exp((-at * at) / (128 * strength * strength)),
		);
		if (!(weight > 0)) break;
		weights.push(weight);
	}
	return { weights, first: -Math.floor(weights.length / 2) };
}

/** The lowest strength of each sharpen kernel, and what it takes from the neighbours of a 21. */
const SHARPEN = [
	[0.875, [6, 2, 1]],
	[0.625, [5, 2, 1]],
	[0.5, [4, 2, 1]],
	[0.375, [4, 1]],
	[0.125, [3, 1]],
	[0, [2, 1]],
] as const;

function sharpenKernel(strength: number): Kernel {
	const [, taken] = SHARPEN.find(([from]) => strength >= from)!;
	const side = taken.map((weight) => -weight);
	return { weights: [...[...side].reverse(), 21, ...side], first: -taken.length };
}

/** One pass along the rows. Beyond an edge is its mirror image, which has the edge pixel once. */
function alongRows(pixels: Uint8ClampedArray, width: number, { weights, first }: Kernel): void {
	const stride = width * 4;
	const total = weights.reduce((sum, weight) => sum + weight, 0);
	const reach = weights.length;
	const row = new Uint8Array(stride + 2 * reach * 4);
	const sums = new Int32Array(stride);
	for (let start = 0; start < pixels.length; start += stride) {
		row.set(pixels.subarray(start, start + stride), reach * 4);
		for (let beyond = 1; beyond < reach; beyond++)
			for (let channel = 0; channel < 4; channel++) {
				row[(reach - beyond) * 4 + channel] = pixels[start + beyond * 4 + channel]!;
				row[(reach + width - 1 + beyond) * 4 + channel] =
					pixels[start + (width - 1 - beyond) * 4 + channel]!;
			}
		sums.fill(0);
		for (let i = 0; i < reach; i++) {
			const weight = weights[i]!;
			const from = (reach + first + i) * 4;
			for (let at = 0; at < stride; at++) sums[at] = sums[at]! + weight * row[from + at]!;
		}
		for (let at = 0; at < stride; at++) pixels[start + at] = Math.floor(sums[at]! / total);
	}
}

/** The same along the columns, from the bottom up: Visio stores the last row first. */
function alongColumns(
	pixels: Uint8ClampedArray,
	width: number,
	height: number,
	{ weights, first }: Kernel,
): void {
	const stride = width * 4;
	const total = weights.reduce((sum, weight) => sum + weight, 0);
	const source = pixels.slice();
	const sums = new Int32Array(stride);
	for (let y = 0; y < height; y++) {
		sums.fill(0);
		weights.forEach((weight, i) => {
			const row = Math.abs(y - first - i);
			const from = (row < height ? row : 2 * (height - 1) - row) * stride;
			for (let at = 0; at < stride; at++) sums[at] = sums[at]! + weight * source[from + at]!;
		});
		for (let at = 0; at < stride; at++) pixels[y * stride + at] = Math.floor(sums[at]! / total);
	}
}

/**
 * The median of the pixels above, at and below `at`, each with the one to its left and right, per
 * channel. Three exchanges per row order it. The median is then the middle one of the highest low,
 * the middle middle and the lowest high.
 */
function median(
	pixels: Uint8ClampedArray,
	at: number,
	above: number,
	below: number,
	left: number,
	right: number,
): void {
	const { min, max } = Math;
	for (const end = at + 3; at < end; at++) {
		let low = 0;
		let high = 255;
		let first = 0;
		let second = 0;
		let middle = 0;
		for (let row = 0; row < 3; row++) {
			const from = at + (row === 0 ? above : row === 1 ? 0 : below);
			const a = pixels[from + left]!;
			const b = pixels[from]!;
			const c = pixels[from + right]!;
			const least = min(a, b);
			const most = max(a, b);
			low = max(low, min(least, c));
			high = min(high, max(most, c));
			first = second;
			second = middle;
			middle = max(least, min(most, c));
		}
		middle = max(min(first, second), min(max(first, second), middle));
		pixels[at] = max(min(low, high), min(max(low, high), middle));
	}
}

/**
 * The median of 3 by 3 pixels, written back at once, so each sees the ones done before: first the
 * outer rows from the left and the outer columns from the bottom, next to their mirror image, then
 * the pixels inside row by row from the bottom.
 */
function denoise(pixels: Uint8ClampedArray, width: number, height: number): void {
	const stride = width * 4;
	const last = (height - 1) * stride;
	for (let x = 0; x < width; x++) {
		const left = x ? -4 : 4;
		const right = x < width - 1 ? 4 : -4;
		median(pixels, x * 4, stride, stride, left, right);
		median(pixels, last + x * 4, -stride, -stride, left, right);
	}
	// The corners a second time.
	for (let row = last; row >= 0; row -= stride) {
		const above = row ? -stride : stride;
		const below = row < last ? stride : -stride;
		median(pixels, row, above, below, 4, 4);
		median(pixels, row + stride - 4, above, below, -4, -4);
	}
	for (let row = last - stride; row > 0; row -= stride)
		for (let at = row + 4; at < row + stride - 4; at += 4)
			median(pixels, at, -stride, stride, -4, 4);
}

/**
 * Change `pixels` (RGBA, the colours not multiplied by the opacity) to what Visio paints for the
 * cells: denoised, then blurred, then sharpened. Opacity is blurred and sharpened like a colour.
 */
export function filterVisioPixels(
	pixels: Uint8ClampedArray,
	width: number,
	height: number,
	filter: VisioPictureFilter,
): void {
	if (filter.denoise && Math.min(width, height) > 2) denoise(pixels, width, height);
	for (const kernel of [
		...(filter.blur ? [blurKernel(filter.blur)] : []),
		...(filter.sharpen ? [sharpenKernel(filter.sharpen)] : []),
	]) {
		const { length } = kernel.weights;
		if (length < 2 || length > Math.min(width, height)) continue;
		alongRows(pixels, width, kernel);
		alongColumns(pixels, width, height, kernel);
	}
}
