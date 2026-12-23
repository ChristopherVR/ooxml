import { describe, expect, it } from 'vitest';
import { regionMask, withinPixels } from './region-mask';
import type { Region } from '../geometry/polygon-region';

const mask = (region: Region, width: number, height: number) => [
	...regionMask(withinPixels(region, width, height, { left: 1e6 })!, width, height),
];

describe('regionMask', () => {
	it('covers pixels by the share of them inside', () => {
		const box = {
			polygons: [
				[
					[0.5, 0],
					[2.25, 0],
					[2.25, 1.5],
					[0.5, 1.5],
				] as const,
			],
		};
		expect(mask(box, 4, 2)).toEqual([128, 255, 64, 0, 64, 128, 32, 0]);
	});

	it('follows a flat slope across several columns, and one beyond the picture', () => {
		// The area under the diagonal of a 4 x 1 row: 1/8, 3/8, 5/8 and 7/8 of its pixels.
		const slope = {
			polygons: [
				[
					[0, 1],
					[4, 0],
					[4, 1],
				] as const,
			],
		};
		expect(mask(slope, 4, 1)).toEqual([32, 96, 159, 223]);
		const wide = {
			polygons: [
				[
					[-4, -1],
					[12, -1],
					[12, 5],
					[-4, 5],
				] as const,
			],
		};
		expect(mask(wide, 3, 2)).toEqual([255, 255, 255, 255, 255, 255]);
	});

	it('leaves holes open', () => {
		const ring = {
			polygons: [
				[
					[0, 0],
					[3, 0],
					[3, 3],
					[0, 3],
				] as const,
				[
					[1, 1],
					[2, 1],
					[2, 2],
					[1, 2],
				] as const,
			],
			evenOdd: true,
		};
		expect(mask(ring, 3, 3)).toEqual([255, 255, 255, 255, 0, 255, 255, 255, 255]);
	});
});
