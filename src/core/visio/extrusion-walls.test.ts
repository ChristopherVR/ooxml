import { describe, expect, it } from 'vitest';
import { wallsAround, type WallBudget } from './extrusion-walls';

const box = (low: number, high: number, bottom = low, top = high) => [
	{ x: low, y: bottom },
	{ x: high, y: bottom },
	{ x: high, y: top },
	{ x: low, y: top },
];
/** The walls that face right, as `x: from bottom to top`. */
const facingRight = (outlines: Parameters<typeof wallsAround>[0]) =>
	wallsAround(outlines)
		.filter((wall) => wall.x > 0.99)
		.map(({ from, to }) =>
			[from.x, Math.min(from.y, to.y), Math.max(from.y, to.y)].map((v) => +v.toFixed(6)),
		)
		.sort((a, b) => a[0]! - b[0]! || a[1]! - b[1]!);

describe('the walls of an extruded area', () => {
	it('face into a hole, whichever way its outline runs', () => {
		const expected = [
			[1, 1, 3],
			[4, 0, 4],
		];
		expect(facingRight([box(0, 4), box(1, 3)])).toEqual(expected);
		expect(facingRight([box(0, 4), box(1, 3).reverse()])).toEqual(expected);
	});
	it('face out again of what stands in the hole', () => {
		expect(facingRight([box(0, 6), box(1, 5), box(2, 4)])).toEqual([
			[1, 1, 5],
			[4, 2, 4],
			[6, 0, 6],
		]);
	});
	it('change sides where two outlines cross', () => {
		expect(facingRight([box(0, 4), box(2, 6)])).toEqual([
			[2, 2, 4],
			[4, 0, 2],
			[6, 2, 6],
		]);
	});
	it('are missing where two boxes touch', () => {
		expect(facingRight([box(0, 2), box(2, 4, 0, 2)])).toEqual([[4, 0, 2]]);
	});
	/** A star whose edges nearly all cross each other. */
	const star = (count: number) =>
		Array.from({ length: count }, (_, i) => {
			const angle = (2 * Math.PI * i * ((count - 1) / 2)) / count;
			return { x: Math.cos(angle), y: Math.sin(angle) };
		});
	it('are not worked out for very many crossings', () => {
		expect(wallsAround([star(31)]).length).toBeGreaterThan(31 * 20);
		expect(wallsAround([star(999)])).toHaveLength(999);
	});
	it('are not worked out once a page has compared too many edges', () => {
		const budget: WallBudget = { pairs: 300 };
		wallsAround([box(0, 1)], budget);
		expect(budget.short).toBeUndefined();
		budget.pairs = 300;
		const ring = [box(0, 4), box(1, 3)];
		const holes = Array.from({ length: 3 }, () =>
			wallsAround(ring, budget).filter((wall) => wall.x > 0.99 && wall.from.x === 1),
		);
		// Each takes 8 edges against 8, and against both sides of 8 pieces.
		expect(holes.map((walls) => walls.length)).toEqual([1, 0, 0]);
		expect(budget.pairs).toBeLessThan(300 - 64 * 3 + 1);
		expect(budget.short).toBe(true);
	});
	it('are not worked out against each other for very many edges', () => {
		const boxes = Array.from({ length: 20_000 }, (_, i) => box(i * 2, i * 2 + 1, 0, 1));
		expect(wallsAround(boxes)).toHaveLength(80_000);
	});
});
