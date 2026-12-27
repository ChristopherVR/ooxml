import { describe, expect, it } from 'vitest';
import { cubicRange } from './svg-path-curves';

describe('cubicRange', () => {
	it('reaches as far as the curve and not as far as its control points', () => {
		expect(cubicRange(0, 3, 3, 0)).toEqual([0, 2.25]);
		expect(cubicRange(0, 1, 2, 3)).toEqual([0, 3]);
		expect(cubicRange(5, 5, 5, 5)).toEqual([5, 5]);
	});
	it('agrees with samples of curves that turn twice, once and never', () => {
		const curves: [number, number, number, number][] = [
			[0, 4, -3, 1],
			[2, -1, 0, 2],
			[0, 1, 1, 0],
			[1, 1, 3, 0],
			[0, -1, 2, 2],
			[0, 0, 3, 0],
			// Its square term is zero.
			[0, 2, 1, -3],
		];
		for (const p of curves) {
			const samples = Array.from({ length: 2001 }, (_, index) => {
				const t = index / 2000,
					u = 1 - t;
				return u ** 3 * p[0] + 3 * u * u * t * p[1] + 3 * u * t * t * p[2] + t ** 3 * p[3];
			});
			const [least, greatest] = cubicRange(...p);
			expect(least).toBeCloseTo(Math.min(...samples), 5);
			expect(greatest).toBeCloseTo(Math.max(...samples), 5);
		}
	});
});
