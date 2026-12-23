import { describe, expect, it } from 'vitest';
import { intersectRegions, regionArea, type Region, type RegionPoint } from './polygon-region';

const budget = () => ({ left: 5_000_000 });
const square = (x: number, y: number, size: number): RegionPoint[] => [
	[x, y],
	[x + size, y],
	[x + size, y + size],
	[x, y + size],
];

/** Whether the point is filled, by the winding of every polygon around it. */
function filled({ polygons, evenOdd }: Region, x: number, y: number): boolean {
	let winding = 0;
	for (const polygon of polygons)
		for (const [index, [ax, ay]] of polygon.entries()) {
			const [bx, by] = polygon[(index + 1) % polygon.length]!;
			if (ay <= y === by <= y) continue;
			if (ax + ((y - ay) * (bx - ax)) / (by - ay) > x) winding += by > ay ? 1 : -1;
		}
	return evenOdd ? winding % 2 !== 0 : winding !== 0;
}

/** A repeatable source of numbers from 0 to 1. */
function random(seed: number): () => number {
	let state = seed;
	return () => {
		state = (state * 48271) % 2147483647;
		return state / 2147483647;
	};
}

describe('intersectRegions', () => {
	it('keeps dents, holes and separate parts', () => {
		const comb: RegionPoint[] = [
			[0, 0],
			[30, 0],
			[30, 30],
			[20, 30],
			[20, 10],
			[10, 10],
			[10, 30],
			[0, 30],
		];
		const teeth = intersectRegions(
			{ polygons: [comb] },
			{ polygons: [square(-5, 20, 100)] },
			budget(),
		)!;
		expect(teeth.polygons).toHaveLength(2);
		expect(regionArea(teeth)).toBeCloseTo(200, 9);
		const ring = { polygons: [square(0, 0, 30), square(10, 10, 10)], evenOdd: true };
		const cut = intersectRegions(ring, { polygons: [square(5, 5, 20)] }, budget())!;
		expect(cut.polygons).toHaveLength(2);
		expect(regionArea(cut)).toBeCloseTo(300, 9);
		expect(filled(cut, 15, 15)).toBe(false);
		// The same squares by the non-zero rule have no hole.
		expect(
			regionArea(intersectRegions({ polygons: ring.polygons }, undefined, budget())!),
		).toBeCloseTo(900, 9);
	});

	it('joins what touches or overlaps along a side', () => {
		const two = { polygons: [square(0, 0, 10), square(10, 0, 10), square(5, 0, 10)] };
		expect(intersectRegions(two, undefined, budget())!.polygons).toEqual([
			expect.arrayContaining([
				[0, 0],
				[20, 0],
				[20, 10],
				[0, 10],
			]),
		]);
		const apart = intersectRegions(
			{ polygons: [square(0, 0, 10)] },
			{ polygons: [square(10, 0, 10)] },
			budget(),
		)!;
		expect(regionArea(apart)).toBe(0);
	});

	it('fills what both fill, for tangled polygons under either rule', () => {
		const next = random(7);
		for (let round = 0; round < 60; round++) {
			// Some corners on whole numbers, so that corners and sides meet exactly.
			const at = () => (round % 2 ? next() * 100 : Math.round(next() * 8) * 12.5);
			const shape = (corners: number): Region => ({
				polygons: [0, 1].map(() =>
					Array.from({ length: corners }, (): RegionPoint => [at(), at()]),
				),
				evenOdd: next() > 0.5,
			});
			const [a, b] = [shape(3 + (round % 9)), shape(3 + (round % 5))];
			const both = intersectRegions(a, b, budget())!;
			for (let probe = 0; probe < 200; probe++) {
				const [x, y] = [next() * 100, next() * 100];
				const expected = filled(a, x, y) && filled(b, x, y);
				expect(filled(both, x, y)).toBe(expected);
				expect(filled({ ...both, evenOdd: true }, x, y)).toBe(expected);
			}
		}
	});

	it('stops at its budget and refuses coordinates out of range', () => {
		const next = random(3);
		const tangle = {
			polygons: [Array.from({ length: 5000 }, (): RegionPoint => [next() * 100, next() * 100])],
		};
		const spent = { left: 200_000 };
		expect(intersectRegions(tangle, undefined, spent)).toBeUndefined();
		expect(spent.left).toBeLessThan(0);
		for (const bad of [Number.NaN, Infinity, 1e12])
			expect(
				intersectRegions({ polygons: [[...square(0, 0, 1), [bad, 0]]] }, undefined, budget()),
			).toBeUndefined();
	});
});
