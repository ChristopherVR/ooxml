import { describe, expect, it } from 'vitest';
import type { VisioWalkEnd } from './connector-route-sides';
import { visioWalkPath, visioWalkRoute } from './connector-route-walk';
import curveEvidence from './__fixtures__/curved-route-native.json';
import { cornerCurveKnots } from './connector-curve-spans';

/** An unrotated shape one inch wide and three quarters high, as Visio's Process shape. */
const shape = (x: number, y: number, width = 1, height = 0.75): VisioWalkEnd => {
	const left = x - width / 2,
		right = x + width / 2,
		bottom = y - height / 2,
		top = y + height / 2;
	return {
		shape: {
			sites: [
				{ point: { x, y: bottom }, normal: { x: 0, y: -1 } },
				{ point: { x: right, y }, normal: { x: 1, y: 0 } },
				{ point: { x, y: top }, normal: { x: 0, y: 1 } },
				{ point: { x: left, y }, normal: { x: -1, y: 0 } },
			],
			bounds: { minX: left, maxX: right, minY: bottom, maxY: top },
			center: { x, y },
			corners: [
				{ x: left, y: bottom },
				{ x: right, y: bottom },
				{ x: right, y: top },
				{ x: left, y: top },
			],
		},
	};
};
const path = (x: number, y: number) =>
	visioWalkPath(shape(5, 5), shape(x, y))!.map((point) => [
		Number(point.x.toFixed(4)),
		Number(point.y.toFixed(4)),
	]);

describe("Visio's walking glue path", () => {
	it('checks a curved corner against supplied obstacles inside its orthogonal legs', () => {
		const begin = shape(0, 0, 1, 1),
			end = shape(3, 3, 1, 1);
		const blocker = { minX: 0.4, maxX: 0.55, minY: 2.46, maxY: 2.6 };
		expect(visioWalkRoute(begin, end, 'right-angle', [blocker])).toEqual([
			{ x: 0, y: 0.5 },
			{ x: 0, y: 3 },
			{ x: 2.5, y: 3 },
		]);
		expect(visioWalkRoute(begin, end, 'curved')).toHaveLength(5);
		expect(visioWalkRoute(begin, end, 'curved', [blocker])).toBeUndefined();
		expect(
			visioWalkRoute(begin, end, 'curved', [{ minX: 1, maxX: 1.2, minY: 1, maxY: 1.2 }]),
		).toEqual(visioWalkRoute(begin, end, 'curved'));
	});

	it.each(
		curveEvidence.cases.filter((row) => row.begin[0] !== row.end[0] && row.begin[1] !== row.end[1]),
	)('matches all native corner controls and knots for $target', (row) => {
		const [x, y, width = 1, height = 1] = row.target;
		const curve = visioWalkRoute(shape(2, 6, 1, 1), shape(x!, y!, width, height), 'curved')!;
		const values = row.rows[1]!.cells[6]!.formula.match(/NURBS\((.*)\)/)![1]!
			.split(',')
			.map(Number);
		const dx = row.end[0]! - row.begin[0]!;
		const dy = row.end[1]! - row.begin[1]!;
		const expected = [row.begin];
		for (let i = 4; i < values.length; i += 4)
			expected.push([
				row.begin[0]! + values[i]! * (values[2] === 0 ? dx : 1),
				row.begin[1]! + values[i + 1]! * (values[3] === 0 ? dy : 1),
			]);
		expected.push(row.end);
		expect(curve).toHaveLength(5);
		curve.forEach((point, i) => {
			expect(point.x).toBeCloseTo(expected[i]![0]!, 10);
			expect(point.y).toBeCloseTo(expected[i]![1]!, 10);
		});
		const knots = cornerCurveKnots(curve);
		expect(knots[0]).toBeCloseTo(row.rows[1]!.cells[2]!.value, 10);
		expect(knots[1]).toBeCloseTo(values[0]!, 10);
	});
	it.each(
		curveEvidence.cases.filter((row) => row.begin[0] === row.end[0] || row.begin[1] === row.end[1]),
	)('matches native curved facing-side endpoints for $target', (row) => {
		const [x, y, width = 1, height = 1] = row.target;
		const curve = visioWalkRoute(shape(2, 6, 1, 1), shape(x!, y!, width, height), 'curved')!;
		expect(curve).toHaveLength(4);
		for (const [actual, expected] of [
			[curve[0]!, row.begin],
			[curve[3]!, row.end],
		] as const) {
			expect(actual.x).toBeCloseTo(expected[0]!, 10);
			expect(actual.y).toBeCloseTo(expected[1]!, 10);
		}
		const constantAxis = row.begin[0] === row.end[0] ? 'x' : 'y';
		for (const point of curve) expect(point[constantAxis]).toBeCloseTo(curve[0]![constantAxis], 10);
	});

	it('does not apply overlapping-side curves through obstacles or to rotated outlines', () => {
		const target = shape(6, 6.2, 1, 1);
		expect(
			visioWalkRoute(shape(2, 6, 1, 1), target, 'curved', [{ minX: 3, maxX: 4, minY: 5, maxY: 7 }]),
		).toBeUndefined();
		target.shape!.corners = [
			{ x: 6, y: 5.5 },
			{ x: 6.7, y: 6.2 },
			{ x: 6, y: 6.9 },
			{ x: 5.3, y: 6.2 },
		];
		const curve = visioWalkRoute(shape(2, 6, 1, 1), target, 'curved')!;
		expect(curve[0]!.y).toBe(6);
	});
	// Every expectation is a position recorded from Visio 16 for a Process shape at (5, 5)
	// connected to another one at the given place.
	it('runs straight or with one near jog between sides that face each other', () => {
		expect(path(8, 5)).toEqual([
			[5.5, 5],
			[7.5, 5],
		]);
		expect(path(8, 5.2)).toEqual([
			[5.5, 5],
			[5.6875, 5],
			[5.6875, 5.2],
			[7.5, 5.2],
		]);
		expect(path(5.4, 8)).toEqual([
			[5, 5.375],
			[5, 5.5625],
			[5.4, 5.5625],
			[5.4, 7.625],
		]);
		// A short crossing turns five sixteenths of the way over.
		expect(path(5.5, 5.9)).toEqual([
			[5, 5.375],
			[5, 5.4219],
			[5.5, 5.4219],
			[5.5, 5.525],
		]);
	});

	it('leaves sideways and enters from below when the shapes overlap or nearly meet in height', () => {
		for (const [x, y, endY] of [
			[8, 5.5, 5.125],
			[8, 5.8, 5.425],
			[8, 6, 5.625],
			[6.05, 5.5, 5.125],
		] as const)
			expect(path(x, y)).toEqual([
				[5.5, 5],
				[x, 5],
				[x, endY],
			]);
	});

	it('otherwise leaves up or down and enters from the side', () => {
		expect(path(8, 7)).toEqual([
			[5, 5.375],
			[5, 7],
			[7.5, 7],
		]);
		expect(path(2, 3)).toEqual([
			[5, 4.625],
			[5, 3],
			[2.5, 3],
		]);
		expect(path(5.9, 8)).toEqual([
			[5, 5.375],
			[5, 8],
			[5.4, 8],
		]);
		expect(path(6.2, 5.9)).toEqual([
			[5, 5.375],
			[5, 5.9],
			[5.7, 5.9],
		]);
	});

	it('ends on a fixed point, gives way when blocked and clips a centre-to-centre run', () => {
		// An end on a connection point: the path still leaves downwards first.
		expect(visioWalkPath(shape(2, 6), { point: { x: 6.5, y: 4 } })).toEqual([
			{ x: 2, y: 5.625 },
			{ x: 2, y: 4 },
			{ x: 6.5, y: 4 },
		]);
		expect(visioWalkPath(shape(5, 5), shape(5.2, 5.2))).toBeUndefined();
		const blocker = { minX: 6, maxX: 7, minY: 4, maxY: 6 };
		expect(visioWalkRoute(shape(5, 5), shape(8, 5), 'right-angle', [blocker])).toBeUndefined();
		expect(visioWalkRoute(shape(2, 6), shape(6, 3), 'straight')).toEqual([
			{ x: 2.5, y: 5.625 },
			{ x: 5.5, y: 3.375 },
		]);
		const curve = visioWalkRoute(shape(2, 6), shape(6, 3), 'curved')!;
		expect(curve).toHaveLength(5);
		// It leaves downwards and arrives from the left, like the right-angle path.
		expect(curve[1]!.x).toBe(2);
		expect(curve[2]!.y).toBe(3);
	});
});
