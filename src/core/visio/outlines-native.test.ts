import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { svgArcCenter, svgArcPoint } from '../geometry/svg-path-curves';
import native from './__fixtures__/outlines-native.json';
import { visioFillOutline } from './fill-outline';
import { parseVsdx } from './index';

const file = new URL('./__fixtures__/outlines-native.vsdx', import.meta.url);

/** The circular arcs of path data: the radius and the point each runs to. */
const arcsOf = (path: string) =>
	[...path.matchAll(/A (\S+) (\S+) \S+ \d \d (\S+) (\S+)/g)]
		.map(([, ...values]) => values.map(Number) as [number, number, number, number])
		.filter(([rx, ry]) => Math.abs(rx - ry) < 1e-6)
		.map(([radius, , x, y]) => [radius, x, y]);

const near = (own: readonly number[], arc: readonly number[]) =>
	own.every((value, at) => Math.abs(value - arc[at]!) < 0.002);

describe('outlines, against what Visio 16 draws of them', async () => {
	const page = (await parseVsdx(new Uint8Array(readFileSync(file)))).pages[0]!;
	const pathOf = (name: string) =>
		page.shapes.find((shape) => shape.name === name)!.geometry[0]!.path;

	it.each(Object.entries(native.shapes))('gives %s the same arcs', (name, { arcs: exported }) => {
		const own = arcsOf(pathOf(name));
		// The SVG of Visio rounds one corner of these that its page and its PNG export leave alone.
		const more = /^(repeated point|move on the way|with an ellipse|closed twice)/.test(name);
		const arcs = more ? exported.filter((arc) => own.some((value) => near(value, arc))) : exported;
		if (more) expect(arcs).toHaveLength(exported.length - 1);
		expect(own.length, JSON.stringify(own)).toBe(arcs.length);
		arcs.forEach((arc, index) => expect(near(own[index]!, arc), `arc ${index}`).toBe(true));
	});
	it.each(Object.entries(native.shapes).filter(([name]) => !name.endsWith(' line')))(
		'fills %s in the same places',
		(name, { grid }) => {
			const inside = filled(visioFillOutline(pathOf(name)));
			const own = grid.map((row, down) =>
				[...row]
					.map((seen, across) => {
						if (seen === '?') return seen;
						// Beside the place, which can be on an edge.
						if (inside(-0.098 + 0.15 * across, -0.099 + 0.15 * (8 - down))) return '#';
						return seen === '#' ? '.' : seen;
					})
					.join(''),
			);
			expect(own).toEqual(grid);
		},
	);
});

/** Whether a point is in the area of path data, by the even-odd rule. */
function filled(path: string) {
	const edges: [number, number, number, number][] = [];
	let [x, y, startX, startY] = [0, 0, 0, 0];
	const to = (toX: number, toY: number) => {
		edges.push([x, y, toX, toY]);
		[x, y] = [toX, toY];
	};
	for (const [, letter, rest] of path.matchAll(/([MLACQZ])([^MLACQZ]*)/g)) {
		const v = rest!.trim().split(/\s+/).map(Number);
		const from = [x, y] as const;
		if (letter === 'M') {
			to(startX, startY);
			[x, y] = [startX, startY] = [v[0]!, v[1]!];
		} else if (letter === 'L') to(v[0]!, v[1]!);
		else if (letter === 'Z') to(startX, startY);
		else if (letter === 'A') {
			const arc = svgArcCenter({ x, y }, v[0]!, v[1]!, v[2]!, !!v[3], !!v[4], {
				x: v[5]!,
				y: v[6]!,
			})!;
			for (let i = 1; i <= 32; i++) {
				const point = svgArcPoint(arc, arc.theta1 + (arc.deltaTheta * i) / 32);
				to(point.x, point.y);
			}
		} else
			for (let i = 1; i <= 32; i++) {
				let points = [
					from,
					...v.flatMap((_, at) => (at % 2 ? [] : [[v[at]!, v[at + 1]!] as const])),
				];
				while (points.length > 1)
					points = points
						.slice(1)
						.map((point, at) => [
							points[at]![0] + ((point[0] - points[at]![0]) * i) / 32,
							points[at]![1] + ((point[1] - points[at]![1]) * i) / 32,
						]);
				to(...points[0]!);
			}
	}
	to(startX, startY);
	return (px: number, py: number) =>
		edges.filter(
			([ax, ay, bx, by]) => ay > py !== by > py && px < ax + ((py - ay) / (by - ay)) * (bx - ax),
		).length %
			2 ===
		1;
}
