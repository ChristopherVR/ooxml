import { describe, expect, it } from 'vitest';
import { createProjection } from '../solid-3d';
import { convergingCells } from './converge';

const turn = { x: 0.7, y: -0.5, z: 0.2, perspective: 1.4 };
const corners = (clip: string) =>
	[...clip.matchAll(/(-?[\d.]+) (-?[\d.]+)/g)].map(([, x, y]) => [Number(x), Number(y)] as const);

describe('a flat drawing seen with a perspective', () => {
	it('is shown in triangles that meet, each nearly in its place', () => {
		const projection = createProjection(turn, { x: 1.5, y: 1 });
		const cells = convergingCells(projection, [-0.5, 0, 3.5, 2], 1, false)!;
		let area = 0;
		for (const { clip, matrix } of cells) {
			const [a, b, c] = corners(clip);
			area += Math.abs((b![0] - a![0]) * (c![1] - a![1]) - (b![1] - a![1]) * (c![0] - a![0])) / 2;
			const middle = [(a![0] + b![0] + c![0]) / 3, (a![1] + b![1] + c![1]) / 3] as const;
			for (const [index, [x, y]] of [a!, b!, c!, middle].entries()) {
				const seen = projection.point(x, y);
				const own = [
					matrix[0] * x + matrix[2] * y + matrix[4],
					matrix[1] * x + matrix[3] * y + matrix[5],
				] as const;
				// The corners are exact, but for the rounding of path data.
				expect(Math.hypot(seen.x - own[0], seen.y - own[1])).toBeLessThan(index < 3 ? 1e-4 : 0.004);
			}
		}
		expect(area).toBeCloseTo(8, 3);
	});
	it('lets the triangles reach over each other for what cannot add them up', () => {
		const projection = createProjection(turn, { x: 1.5, y: 1 });
		const [exact, lapped] = [false, true].map((lap) =>
			convergingCells(projection, [0, 0, 3, 2], 2, lap)!,
		);
		expect(lapped!.length).toBe(exact!.length);
		for (const [i, { clip, matrix }] of lapped!.entries()) {
			expect(matrix).toEqual(exact![i]!.matrix);
			const [inner, outer] = [corners(exact![i]!.clip), corners(clip)];
			for (const [j, a] of inner.entries()) {
				const [b, c] = [inner[(j + 1) % 3]!, outer[j]!];
				const [dx, dy] = [b[0] - a[0], b[1] - a[1]];
				// Counter-clockwise: how far outside of the side its new corner lies, in local units.
				const out = ((c[0] - a[0]) * dy - (c[1] - a[1]) * dx) / Math.hypot(dx, dy);
				expect(out).toBeCloseTo(1 / 768, 4);
			}
		}
	});
	it('needs no triangles without a perspective, or without an area', () => {
		const flat = createProjection({ ...turn, perspective: 0 }, { x: 1, y: 1 });
		expect(convergingCells(flat, [0, 0, 2, 2], 1, false)).toBeUndefined();
		const projection = createProjection(turn, { x: 1, y: 1 });
		for (const box of [
			[0, 0, 0, 2],
			[0, 0, NaN, 2],
		] as const)
			expect(convergingCells(projection, [...box], 1, false)).toBeUndefined();
	});
	it('stays within its number of triangles for any size', () => {
		for (const size of [1e-9, 1, 1e4, 1e9])
			for (const x of [0.7, Math.PI / 2, 3]) {
				const projection = createProjection(
					{ ...turn, x, perspective: 3 },
					{ x: size / 2, y: size / 2 },
				);
				const cells = convergingCells(projection, [0, 0, size, size], 1, true)!;
				expect(cells.length).toBeLessThanOrEqual(300);
				for (const { matrix, clip } of cells) {
					expect(matrix.every(Number.isFinite)).toBe(true);
					expect(clip).not.toMatch(/NaN|Infinity/);
				}
			}
	});
});
