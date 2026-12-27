import { describe, expect, it } from 'vitest';
import { cutVisioPath } from './cut-path';

const same = [1, 0, 0, 1, 0, 0] as const;
const box = 'M 0 0 L 2 0 L 2 2 L 0 2 Z';
const above = (y: number) => [0, 1, -y] as const;
type Point = readonly [number, number];
const rings = (path: string): Point[][] =>
	path
		.split('M')
		.slice(1)
		.map((part) =>
			[...part.matchAll(/(-?[\d.]+) (-?[\d.]+)/g)].map(
				([, x, y]) => [Number(x), Number(y)] as const,
			),
		);
const data = (points: readonly Point[]) =>
	`M ${points.map((point) => point.join(' ')).join(' L ')} Z`;
/** How often the rings go around a point: what is filled goes around it at least once. */
function winding(all: readonly Point[][], [x, y]: Point): number {
	let count = 0;
	for (const ring of all)
		for (const [i, [x1, y1]] of ring.entries()) {
			const [x2, y2] = ring[(i + 1) % ring.length]!;
			if (y1 <= y !== y2 <= y && x < x1 + ((y - y1) / (y2 - y1)) * (x2 - x1))
				count += y2 > y1 ? 1 : -1;
		}
	return count;
}
/** Every edge along the line `y`, from left to right. */
const seams = (all: readonly Point[][], y: number) =>
	all.flatMap((ring) =>
		ring.flatMap(([x1, y1], i) => {
			const [x2, y2] = ring[(i + 1) % ring.length]!;
			return Math.abs(y1 - y) < 1e-5 && Math.abs(y2 - y) < 1e-5 && x1 !== x2
				? [[Math.min(x1, x2), Math.max(x1, x2)] as const]
				: [];
		}),
	);

describe('a filled path cut along a line', () => {
	it('is closed along the line', () => {
		expect(cutVisioPath(box, same, above(1))).toBe('M 2 1 L 2 2 L 0 2 L 0 1 Z');
	});
	it('stays whole on one side of it and is nothing on the other', () => {
		expect(cutVisioPath(box, same, above(-1))).toBe('M 0 0 L 2 0 L 2 2 L 0 2 Z');
		expect(cutVisioPath(box, same, above(3))).toBe('');
		expect(cutVisioPath(box, same, above(2))).toBe('');
		expect(cutVisioPath('', same, above(0))).toBe('');
	});
	it('is cut where it was moved to', () => {
		expect(cutVisioPath(box, [1, 0, 0, -1, 5, 3], above(2))).toBe('M 5 2 L 5 3 L 7 3 L 7 2 Z');
	});
	it('falls apart into outlines that nothing joins', () => {
		// The legs of an n, those of an m, and the tips of a zigzag that runs the other way around.
		const n = 'M 0 0 L 1 0 L 1 3 L 4 3 L 4 0 L 5 0 L 5 4 L 0 4 Z';
		expect(rings(cutVisioPath(n, same, [0, -1, 2])!)).toHaveLength(2);
		expect(seams(rings(cutVisioPath(n, same, [0, -1, 2])!), 2)).toEqual([
			[4, 5],
			[0, 1],
		]);
		expect(rings(cutVisioPath(n, same, above(2))!)).toHaveLength(1);
		const zigzag = 'M 6 0 L 0 0 L 1 3 L 2 1 L 3 3 L 4 1 L 5 3 Z';
		const tips = rings(cutVisioPath(zigzag, same, above(2))!);
		expect(tips).toHaveLength(3);
		for (const [from, to] of seams(tips, 2)) expect(to - from).toBeLessThan(1.001);
	});
	it('keeps a hole open on the line', () => {
		const hole = 'M 0.5 0.5 L 0.5 1.5 L 1.5 1.5 L 1.5 0.5 Z';
		const cut = rings(cutVisioPath(`${box} ${hole}`, same, above(1))!);
		expect(cut).toHaveLength(1);
		expect(seams(cut, 1).sort((one, other) => one[0] - other[0])).toEqual([
			[0, 0.5],
			[1.5, 2],
		]);
		expect(winding(cut, [1, 1.2])).toBe(0);
		// One drawn the same way around as its frame is filled as well.
		const filled = 'M 0.5 0.5 L 1.5 0.5 L 1.5 1.5 L 0.5 1.5 Z';
		expect(winding(rings(cutVisioPath(`${box} ${filled}`, same, above(1))!), [1, 1.2])).toBe(2);
	});
	it('fills what the path filled, whatever its shape', () => {
		let seed = 7;
		const random = () => (seed = (seed * 48271) % 2147483647) / 2147483647;
		for (let round = 0; round < 300; round++) {
			// Coarse at times, for corners on the line and edges along it.
			const step = round % 3 ? 0 : 0.25;
			const at = () => (step ? Math.round((random() * 4) / step) * step : random() * 4);
			const shapes = Array.from({ length: 1 + (round % 3) }, () =>
				Array.from({ length: 3 + Math.floor(random() * 7) }, () => [at(), at()] as const),
			);
			const cut = rings(cutVisioPath(shapes.map(data).join(' '), same, above(2))!);
			for (let i = 0; i < 40; i++) {
				const point = [random() * 4, random() * 4] as const;
				if (Math.abs(point[1] - 2) < 0.01) continue;
				expect(winding(cut, point)).toBe(point[1] > 2 ? winding(shapes, point) : 0);
			}
			for (const [from, to] of seams(cut, 2))
				for (const share of [0.1, 0.5, 0.9]) {
					const point = [from + (to - from) * share, 2 + 1e-4] as const;
					if (to - from > 0.02) expect(winding(shapes, point), data(shapes[0]!)).not.toBe(0);
				}
		}
	});
	it('follows curves, and writes no more digits than a page needs', () => {
		const parts = cutVisioPath('M 0.5 0.5 C 0.5 1.5 1.5 1.5 1.5 0.5 Z', same, above(1))!;
		expect(
			Math.min(
				...rings(parts)
					.flat()
					.map(([, y]) => y),
			),
		).toBe(1);
		expect(parts.match(/\.\d{6}/)).toBeNull();
	});
});
