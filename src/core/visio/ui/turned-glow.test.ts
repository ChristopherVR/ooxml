// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import type { SolidRender } from '../scene-3d';
import { createProjection, type Turn3d } from '../solid-3d';
import { bluntLineEnds } from './glow-ends';
import { visioPathBox } from './path-box';
import { glowPlane } from './turned-glow';

const size = { width: 2, height: 1 };
const solid = (turn: Partial<Turn3d>, behind = 0): SolidRender => {
	const full = { x: 0, y: 0, z: 0, perspective: 0, ...turn };
	return { projection: createProjection(full, { x: 1, y: 0.5 }), unit: 1, behind } as SolidRender;
};
/** A path of a glow as the page has it. */
const outline = (d: string, more: Record<string, string | number> = {}) => {
	const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
	for (const [name, value] of Object.entries({ d, fill: 'none', stroke: '#f00', ...more }))
		path.setAttribute(name, String(value));
	return path;
};
const free = () => ({ cut: 0 });
const degrees = (value: number) => (value * Math.PI) / 180;
const numbers = (path: string) => path.match(/-?[\d.]+(?:e-?\d+)?/g)!.map(Number);

describe('the plane of a glow in 3-D', () => {
	it('finds a drawn outline again in the plane of its shape', () => {
		const turned = solid({ x: degrees(50), y: degrees(-20), z: degrees(10), perspective: 1 });

		const { projection } = turned;
		const drawn = [
			[0, 0],
			[2, 0],
			[1.7, 0.9],
			[-0.4, 1.3],
		].map(([x, y]) => projection.point(x!, y!));
		const path = `M ${drawn.map(({ x, y }) => `${x} ${y}`).join(' L ')}`;
		const plane = glowPlane(size, turned, [outline(path)], new Map())!;
		const back = numbers(plane.paths[0]!.getAttribute('d')!);
		[0, 0, 2, 0, 1.7, 0.9, -0.4, 1.3].forEach((value, i) => expect(back[i]).toBeCloseTo(value, 4));
	});
	it('is that of the back for a shape with a bevel or a depth', () => {
		for (const perspective of [0, 0.8]) {
			const deep = solid({ x: degrees(-30), y: degrees(20), perspective }, 0.4);
			const { matrix, turn } = glowPlane(size, deep, [], new Map())!;
			const area = outline('M 0 0 L 2 0 L 2 1 L 0 1 Z', { fill: '#f00', stroke: 'none' });
			const drawn = numbers(turn([area], free())[0]!.getAttribute('d')!);
			const [a, b, c, d, e, f] = matrix;
			[
				[0, 0],
				[2, 0],
				[2, 1],
			].forEach(([x, y], i) => {
				const back = deep.projection.point(x!, y!, -0.4);
				const [px, py] = [drawn[2 * i]!, drawn[2 * i + 1]!];
				expect(a * px + c * py + e).toBeCloseTo(back.x, 2);
				expect(b * px + d * py + f).toBeCloseTo(back.y, 2);
			});
		}
	});
	it('leaves a glow without a perspective to its matrix', () => {
		const plane = glowPlane(size, solid({ x: degrees(60) }), [], new Map())!;
		expect(plane.matrix[0]).toBeCloseTo(0.5, 5);
		const line = outline('M 0 0 L 1 0', { 'stroke-width': 1 });
		expect(plane.turn([line], free())).toEqual([line]);
		expect(plane.room([0, 0, 1, 1])).toEqual([0, 0, 1, 1]);
	});
	it('widens a line more where it is nearer', () => {
		// The right side comes towards the viewer.
		const plane = glowPlane(size, solid({ x: degrees(50), perspective: 1.5 }), [], new Map())!;
		const reach = (x: number) => {
			const line = outline(`M ${x} 0 L ${x} 1`, { 'stroke-width': 0.2 });
			const [left, , right] = visioPathBox(
				plane.turn([line], free())[0]!.getAttribute('d')!,
				[1, 0, 0, 1, 0, 0],
			)!;
			return right - left;
		};
		expect(reach(2)).toBeGreaterThan(1.1 * reach(0));
		const area = { fill: '#f00', 'fill-rule': 'evenodd' };
		const looks = (path: Element) =>
			['fill', 'fill-rule', 'stroke', 'stroke-width'].map((name) => path.getAttribute(name));
		const both = outline('M 0 0 L 2 0 L 2 1 Z', { ...area, 'stroke-width': 0.2 });
		expect(plane.turn([both], free()).map(looks)).toEqual([
			['#f00', 'evenodd', 'none', null],
			['#f00', 'nonzero', 'none', null],
		]);
		const fill = outline('M 0 0 L 2 0 L 2 1 Z', { ...area, stroke: 'none' });
		expect(plane.turn([fill], free())).toHaveLength(1);
		// Not once the effects of the page have used what may be cut.
		expect(plane.turn([both], { cut: 2e6 })).toEqual([both]);
	});
	it('is given up edge-on, and when the camera is in the shape', () => {
		expect(glowPlane(size, solid({ x: degrees(90) }), [], new Map())).toBeUndefined();
		const huge = { width: 400, height: 300 };
		expect(
			glowPlane(huge, solid({ x: degrees(80), perspective: 2 }), [], new Map()),
		).toBeUndefined();
		expect(
			glowPlane({ width: 0, height: 0 }, solid({ x: 0.5, perspective: 1 }), [], new Map()),
		).toBeDefined();
	});
	it('is not kept busy by many parts, corners or dashes', () => {
		const started = performance.now();
		const plane = glowPlane(size, solid({ x: 0.5, perspective: 1 }), [], new Map())!;
		const parts = Array.from({ length: 20_000 }, (_, i) => `M 0 ${i} L 1000 ${i}`).join(' ');
		const line = (dash?: string, width: string | number = 0.1) =>
			outline(parts, {
				'stroke-width': width,
				'stroke-linecap': 'round',
				...(dash && { 'stroke-dasharray': dash }),
			});
		plane.turn([line()], free());
		for (const many of ['0.1 0.1', '1e-12 1e-12'].map((dash) => line(dash)))
			expect(plane.turn([many], free())).toEqual([many]);
		for (const dash of ['0 0', 'x', '-1 2', '1e999']) plane.turn([line(dash)], free());
		plane.turn([line('1 1', 'x')], free());
		const { edges, line: whole } = bluntLineEnds(parts, 0.1, 0, [0.1, 0.1]);
		expect(whole).toBe(parts);
		expect(edges.length).toBeLessThan(10_000_000);
		expect(performance.now() - started).toBeLessThan(6000);
	});
});
