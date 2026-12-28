import { describe, expect, it } from 'vitest';
import { roundCorners } from './rounded-corners';

type Point = readonly [number, number];
import { geometryPaths } from './geometry';
import { readSheet } from './sheet';
import { parseXml } from '../xml/index';
import { cell, row, section, xml } from './test-fixtures';

// Independently observed Visio 16 SVG radii in points, divided by 72.
// Reproduce with scripts/office/visio/verify-visio-rounding.ps1; no native document is shipped.
const cases: { name: string; points: Point[]; radii: number[] }[] = [
	{
		name: 'short shared segment',
		points: [
			[0, 0],
			[2, 0],
			[2, 0.2],
			[4, 0.2],
		],
		radii: [0.1, 0.1],
	},
	{
		name: 'short endpoint',
		points: [
			[0, 0],
			[0.1, 0],
			[0.1, 2],
		],
		radii: [0.05],
	},
	{
		name: 'endpoint reservation',
		points: [
			[0, 0],
			[0.4, 0],
			[0.4, 2],
		],
		radii: [0.2],
	},
	{
		name: 'unequal available space',
		points: [
			[0, 0],
			[0.05, 0],
			[0.05, 0.2],
			[2, 0.2],
		],
		radii: [0.025, 0.175],
	},
	{
		name: 'reversed unequal space',
		points: [
			[2, 0.2],
			[0.05, 0.2],
			[0.05, 0],
			[0, 0],
		],
		radii: [0.1, 0.025],
	},
	{
		name: 'two short endpoints',
		points: [
			[0, 0],
			[0.05, 0],
			[0.05, 0.2],
			[0.1, 0.2],
		],
		radii: [0.025, 0.025],
	},
	{
		name: 'three dependent corners',
		points: [
			[0, 0],
			[2, 0],
			[2, 0.2],
			[2.3, 0.2],
			[2.3, 2],
		],
		radii: [0.1, 0.1, 0.2],
	},
	{
		name: 'collinear vertex reservation',
		points: [
			[0, 0],
			[1.95, 0],
			[2, 0],
			[2, 1],
			[4, 1],
		],
		radii: [0.05, 0.25],
	},
	{
		name: 'later unbounded corners',
		points: [
			[0, 0],
			[2, 0],
			[2, 0.2],
			[4, 0.2],
			[4, 2],
			[6, 2],
		],
		radii: [0.1, 0.1, 0.25, 0.25],
	},
];
/** An outline of straight lines through the points, rounded. */
const roundedLines = (points: readonly (readonly [number, number])[], radius: number) =>
	roundCorners(
		points.map((point, i) => `${i ? 'L' : 'M'} ${point[0]} ${point[1]}`),
		radius,
		serialize,
		new Set(),
	);
const serialize = (x: number, y: number) => `${Number(x.toFixed(9))} ${Number(y.toFixed(9))}`;

describe('native-observed ordered connector clamping', () => {
	it.each(cases)('$name agrees with native radii and retains endpoints', ({ points, radii }) => {
		for (const [sx, sy] of [
			[1, 1],
			[-1, 1],
			[1, -1],
			[-1, -1],
		]) {
			const transformed = points.map(([x, y]) => [x * sx! + 3, y * sy! - 7] as const);
			const rounded = roundedLines(transformed, 0.25)!;
			const arcs = [
				...rounded.path.matchAll(/A ([\d.]+) ([\d.]+) 0 0 ([01]) ([\d.-]+) ([\d.-]+)/g),
			];
			expect(arcs.map((arc) => Number(arc[1]))).toEqual(radii);
			expect(arcs.map((arc) => Number(arc[2]))).toEqual(radii);
			expect(rounded.path.startsWith(`M ${serialize(...transformed[0]!)} `)).toBe(true);
			expect(rounded.path.endsWith(`L ${serialize(...transformed.at(-1)!)}`)).toBe(true);
			expect(rounded.added).toBe(radii.length);
		}
	});
	it('normalizes relative coordinates, charges arcs and preserves section paint', () => {
		const contents =
			cell('Rounding', 0.25) +
			section(
				'Geometry',
				cell('NoFill', 1) +
					[
						[0, 0],
						[0.5, 0],
						[0.5, 0.1],
						[1, 0.1],
					]
						.map(([x, y], i) =>
							row(i, i ? 'RelLineTo' : 'RelMoveTo', cell('X', x!) + cell('Y', y!)),
						)
						.join(''),
			);
		const warnings: string[] = [];
		let consumed = 0;
		const sheet = readSheet(parseXml(xml('Shape', contents)).documentElement);
		const paths = geometryPaths(
			sheet,
			4,
			2,
			(code) => warnings.push(code),
			() => {
				consumed++;
			},
		);
		expect(paths).toEqual([
			{
				path: 'M 0 0 L 1.9 0 A 0.1 0.1 0 0 1 2 0.1 L 2 0.1 A 0.1 0.1 0 0 0 2.1 0.2 L 4 0.2',
				fill: false,
				stroke: true,
			},
		]);
		expect(consumed).toBe(6);
		expect(warnings).toEqual([]);
		expect(() =>
			geometryPaths(
				sheet,
				4,
				2,
				() => {},
				() => {
					if (++consumed > 11) throw new Error('budget');
				},
			),
		).toThrow('budget');
	});
	it('declines a clamped arc below serialization precision', () => {
		const tiny = [
			[0, 0],
			[1e-10, 0],
			[1e-10, 1],
		] as const;
		expect(roundedLines(tiny, 0.25)!.added).toBe(0);
	});
});
