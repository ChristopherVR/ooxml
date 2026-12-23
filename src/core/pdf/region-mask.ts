/**
 * How much of each pixel a region covers, for the pictures a clip that is not a rectangle cuts.
 * Every edge adds the area to its right to the pixels it passes, so one pass along each row gives
 * exact coverage without sampling.
 */
import { intersectRegions, type Region, type RegionBudget } from '../geometry/polygon-region';

/** `region` in pixels, inside `width` x `height`; undefined when the budget runs out. */
export const withinPixels = (
	region: Region,
	width: number,
	height: number,
	budget: RegionBudget,
): Region | undefined =>
	intersectRegions(
		region,
		{
			polygons: [
				[
					[0, 0],
					[width, 0],
					[width, height],
					[0, height],
				],
			],
		},
		budget,
	);

/** The coverage (0 to 255) of each pixel by a region `withinPixels` returned. */
export function regionMask(region: Region, width: number, height: number): Uint8Array {
	// Two columns more: an edge adds its area to the pixel after it too.
	const stride = width + 2;
	const sums = new Float32Array(stride * height);
	const add = (row: number, column: number, value: number) => {
		sums[row * stride + column]! += value;
	};
	for (const polygon of region.polygons)
		for (const [index, start] of polygon.entries()) {
			const end = polygon[(index + 1) % polygon.length]!;
			if (start[1] === end[1]) continue;
			const [turn, from, to] = start[1] < end[1] ? [1, start, end] : [-1, end, start];
			const slope = (to[0] - from[0]) / (to[1] - from[1]);
			for (let row = Math.floor(from[1]); row < Math.min(height, Math.ceil(to[1])); row++) {
				const top = Math.max(row, from[1]);
				const bottom = Math.min(row + 1, to[1]);
				const xa = Math.min(width, Math.max(0, from[0] + (top - from[1]) * slope));
				const xb = Math.min(width, Math.max(0, from[0] + (bottom - from[1]) * slope));
				const [x0, x1] = xa < xb ? [xa, xb] : [xb, xa];
				const share = turn * (bottom - top);
				const first = Math.floor(x0);
				const last = Math.max(first + 1, Math.ceil(x1));
				if (last === first + 1) {
					const left = (x0 + x1) / 2 - first;
					add(row, first, share * (1 - left));
					add(row, first + 1, share * left);
					continue;
				}
				// The edge crosses several columns: what lies right of it grows as a ramp.
				let before = 0;
				for (let column = first; column < last; column++) {
					const [a, b] = [Math.max(x0, column), Math.min(x1, column + 1)];
					const crossed = (share * (b - a)) / (x1 - x0);
					const passed = (share * (a - x0)) / (x1 - x0);
					const covered = passed + crossed * (column + 1 - (a + b) / 2);
					add(row, column, covered - before);
					before = covered;
				}
				add(row, last, share - before);
			}
		}
	const mask = new Uint8Array(width * height);
	for (let row = 0; row < height; row++) {
		let sum = 0;
		for (let column = 0; column < width; column++) {
			sum += sums[row * stride + column]!;
			mask[row * width + column] = Math.min(255, Math.round(Math.abs(sum) * 255));
		}
	}
	return mask;
}
