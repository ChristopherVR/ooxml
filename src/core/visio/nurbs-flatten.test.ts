import { describe, expect, it } from 'vitest';
import { normalizedNurbs } from './nurbs';
import { parseVsdx } from './parser';
import { cell, fixture, pathPoints, row, section, shape } from './test-fixtures';

// Independently generated Bernstein coefficients of k*product(t-j/16), j=0..16,
// scaled so y(1/64)=1. Fixed quarter/midpoint probes previously missed every loop.
const ALIAS = [
	0, 9.28059844954701, -44.189179606705224, 131.96610459207767, -299.9224747307209,
	554.991357023364, -863.8055237910094, 1151.019022475428, -1325.79936188791, 1325.79936188791,
	-1151.019022475428, 863.8055237910094, -554.991357023364, 299.9224747307209, -131.96610459207767,
	44.189179606705224, -9.28059844954701, 0,
];
function curve(
	ys: number[],
	knots: number[],
	degree: number,
	work: (n: number) => boolean | void = () => {},
) {
	const notes: string[] = [];
	const path = normalizedNurbs(
		ys.map((y, i) => ({ x: i / (ys.length - 1), y, weight: 1 })),
		knots,
		degree,
		(code) => notes.push(code),
		() => {},
		'test',
		work,
	);
	const points = pathPoints(`M 0 ${ys[0]} ${path ?? ''}`).map((point) => [...point]);
	return { path, points, notes };
}
function bernstein(ys: number[], t: number): number {
	const work = [...ys];
	for (let r = 1; r < work.length; r++)
		for (let i = 0; i < work.length - r; i++) work[i] = (1 - t) * work[i]! + t * work[i + 1]!;
	return work[0]!;
}
function nearest(points: number[][], x: number, y: number): number {
	let best = Infinity;
	for (let i = 1; i < points.length; i++) {
		const a = points[i - 1]!,
			b = points[i]!,
			dx = b[0]! - a[0]!,
			dy = b[1]! - a[1]!,
			sq = dx * dx + dy * dy;
		const t = sq ? Math.max(0, Math.min(1, ((x - a[0]!) * dx + (y - a[1]!) * dy) / sq)) : 0;
		best = Math.min(best, Math.hypot(x - a[0]! - t * dx, y - a[1]! - t * dy));
	}
	return best;
}
describe('control-hull bounded NURBS flattening', () => {
	it('preserves degree17 lobes invisible to fixed flatness probes', () => {
		const result = curve(ALIAS, [...Array<number>(18).fill(0), 1], 17);
		expect(result.path).toBeDefined();
		expect(Math.max(...result.points.map((p) => Math.abs(p[1]!)))).toBeGreaterThan(0.9);
		for (let i = 0; i <= 1024; i++)
			expect(nearest(result.points, i / 1024, bernstein(ALIAS, i / 1024))).toBeLessThanOrEqual(
				0.000101,
			);
	});
	it.each([1, 2, 3, 5, 9, 17, 25])(
		'matches independent polynomial evaluation for degree %i',
		(degree) => {
			const ys = Array.from({ length: degree + 1 }, (_, i) => Math.sin(i) * 0.2);
			const result = curve(ys, [...Array<number>(degree + 1).fill(0), 1], degree);
			expect(result.path).toBeDefined();
			for (let i = 0; i <= 128; i++)
				expect(nearest(result.points, i / 128, bernstein(ys, i / 128))).toBeLessThanOrEqual(
					0.000101,
				);
		},
	);
	it.each([10, 100, 1000, 100_000])(
		'draws a circle of %i inches as CAD programs write it, with weights',
		(radius) => {
			const side = Math.SQRT1_2;
			const circle = [
				[1, 0, 1],
				[1, 1, side],
				[0, 1, 1],
				[-1, 1, side],
				[-1, 0, 1],
				[-1, -1, side],
				[0, -1, 1],
				[1, -1, side],
				[1, 0, 1],
			].map(([x, y, weight]) => ({ x: x! * radius, y: y! * radius, weight: weight! }));
			let segments = 0;
			const path = normalizedNurbs(
				circle,
				[0, 0, 0, 1, 1, 2, 2, 3, 3, 4],
				2,
				() => {},
				() => segments++,
			);
			const points = pathPoints(`M ${radius} 0 ${path}`);
			expect(points).toHaveLength(segments + 1);
			expect(segments).toBeLessThanOrEqual(2048);
			for (const [i, [x, y]] of points.entries()) {
				const [toX, toY] = points[i + 1] ?? [x, y];
				// The middle of a segment is where it lies furthest inside: less than anyone can see.
				expect(Math.hypot((x + toX) / 2, (y + toY) / 2) / radius).toBeGreaterThan(1 - 2e-5);
			}
		},
	);
	it('propagates aggregate work failures instead of converting them into omission diagnostics', () => {
		let work = 0;
		expect(() =>
			curve(ALIAS, [...Array<number>(18).fill(0), 1], 17, (n) => {
				if ((work += n) > 100) throw new Error('work budget');
			}),
		).toThrow('work budget');
		expect(work).toBeGreaterThan(100);
	});
	it('retains a valid curve over a subnormal knot range without parameter midpoint underflow', () => {
		const result = curve([0, 1, 0], [0, 0, 0, Number.MIN_VALUE], 2);
		expect(result.path).toBeDefined();
		expect(result.points.every((p) => p.every(Number.isFinite))).toBe(true);
		expect(nearest(result.points, 0.5, 0.5)).toBeLessThanOrEqual(0.000101);
	});
	it('leaves a curve out, and stops, once the drawing has no work left', () => {
		let refused = 0;
		const { path, notes } = curve(ALIAS, [...Array<number>(18).fill(0), 1], 17, () => {
			refused++;
			return false;
		});
		expect({ path, notes, refused }).toEqual({
			path: undefined,
			notes: ['geometry-limit'],
			refused: 1,
		});
	});
});

describe('many curves in one drawing', () => {
	const numbers = (points: number[][]) => points.map((point) => point.join(',')).join(',');
	/** A cubic wave through `count` control points. */
	const wave = (count: number) => {
		const inner = Array.from({ length: count - 2 }, (_, i) => [
			(i + 1) / count,
			(i + 1) % 2,
			Math.max(0, i - 2),
			1,
		]);
		return {
			start: [0, 0],
			end: [1, 0],
			a: count - 4,
			formula: `NURBS(${count - 3},3,1,1,${numbers(inner)})`,
		};
	};
	/** A circle as CAD programs write it: four quarters with weights. */
	const circle = (r: number) => {
		const side = Math.SQRT1_2;
		const inner = [
			[r, r, 0, side],
			[0, r, 0, 1],
			[-r, r, 1, side],
			[-r, 0, 1, 1],
			[-r, -r, 2, side],
			[0, -r, 2, 1],
			[r, -r, 3, side],
		];
		return { start: [r, 0], end: [r, 0], a: 3, formula: `NURBS(4,2,1,1,${numbers(inner)})` };
	};
	const open = async (count: number, { start, end, a, formula }: ReturnType<typeof wave>) => {
		const outline = section(
			'Geometry',
			row(1, 'MoveTo', cell('X', start[0]!) + cell('Y', start[1]!)) +
				row(
					2,
					'NURBSTo',
					cell('X', end[0]!) +
						cell('Y', end[1]!) +
						cell('A', a) +
						cell('B', 1) +
						cell('C', 0) +
						cell('D', 1) +
						cell('E', formula),
				),
		);
		const shapes = Array.from({ length: count }, (_, i) => shape(String(i + 1), outline));
		const model = await parseVsdx(
			await fixture({ pages: [{ id: '0', contents: `<Shapes>${shapes.join('')}</Shapes>` }] }),
		);
		return {
			drawn: model.pages[0]!.shapes.filter(({ geometry }) => geometry.length).length,
			left: model.diagnostics.filter(({ code }) => code === 'geometry-limit').length,
		};
	};

	it.each([
		['long cubic curves', 20, wave(320)],
		['circles of 1,000 inches', 170, circle(1000)],
	])('draws all %s', async (_, count, one) => {
		expect(await open(count, one)).toEqual({ drawn: count, left: 0 });
	});
	it('opens with the curves past the limit left out', async () => {
		const { drawn, left } = await open(340, circle(100));
		expect(drawn).toBeGreaterThan(300);
		expect(left).toBe(340 - drawn);
		expect(left).toBeGreaterThan(0);
	});
});
