import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { layoutVisioArrowPath, visioArrowApart, visioArrowPlacement } from './arrow-path';
import { visioFilledArrow } from './filled-arrow';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import evidence from './__fixtures__/arrow-paths-native.json';

// Visio 16 SVG exports of arrow 13 (size 6, 0.03 in line) on each kind of end row, recorded by
// scripts/office/visio/record-visio-arrow-paths.ps1 with the drawing it saved.
const drawing = () =>
	new Uint8Array(readFileSync(new URL('./__fixtures__/arrow-paths-native.vsdx', import.meta.url)));
const arrow = visioFilledArrow(evidence.arrow, evidence.size, evidence.lineWidth)!;
type Xy = [number, number];
/** The end point of every command, in order (an arc's end is its last pair). */
function endpoints(path: string): Xy[] {
	return [...path.matchAll(/[MLCA]([^MLCA]*)/g)].map((match) => {
		const numbers = match[1]!
			.trim()
			.split(/[\s,]+/)
			.map(Number);
		return [numbers.at(-2)!, numbers.at(-1)!];
	});
}
function shapes(list: readonly VisioShape[]): VisioShape[] {
	return list.flatMap((shape) => [shape, ...shapes(shape.children)]);
}

describe('native arrowhead setbacks on routed and curved lines', async () => {
	const model = await parseVsdx(drawing());
	const byName = new Map(shapes(model.pages[0]!.shapes).map((shape) => [shape.nameU, shape]));
	const cases = evidence.cases.filter((row) => row.name !== 'polyline');
	it.each(cases)('matches the Visio 16 export of $name', (row) => {
		const shape = byName.get(row.name)!;
		const geometry = shape.geometry[0]!;
		const layout = layoutVisioArrowPath(geometry.path, arrow, arrow, geometry.ends)!;
		expect(layout).toBeDefined();
		// Native markers: begin refX is the begin offset, end refX the negated end offset, in line widths.
		expect(layout.startSetback).toBeCloseTo(row.beginRefX * evidence.lineWidth, 4);
		expect(layout.endSetback).toBeCloseTo(-row.endRefX * evidence.lineWidth, 4);
		// SVG export points are y-down points from the view box top; the model is y-up inches.
		const native = endpoints(row.linePath).map(([x, y]): Xy => [
			x / 72,
			(row.viewBoxHeight - y) / 72,
		]);
		const ours = endpoints(layout.path);
		// The stem and the cut at each end; curves in between are written differently.
		const pairs: [Xy, Xy][] = [
			[ours[0]!, native[0]!],
			[ours[1]!, native[1]!],
			[ours.at(-2)!, native.at(-2)!],
			[ours.at(-1)!, native.at(-1)!],
		];
		for (const [a, b] of pairs) {
			expect(a[0]).toBeCloseTo(b[0], 3);
			expect(a[1]).toBeCloseTo(b[1], 3);
		}
	});
	it('leaves a PolylineTo row whole, as the export does, with the glyph tips on its ends', () => {
		// The export keeps the line whole but offsets the markers as if it had been cut, which would
		// put each tip past the end; Visio's own page render puts the tips on the ends instead.
		const row = evidence.cases.find((c) => c.name === 'polyline')!;
		const geometry = byName.get('polyline')!.geometry[0]!;
		const layout = layoutVisioArrowPath(geometry.path, arrow, arrow, geometry.ends)!;
		expect(layout).toEqual({ path: geometry.path, startSetback: 0, endSetback: 0 });
		const native = endpoints(row.linePath);
		expect(endpoints(layout.path).at(-1)![0]).toBeCloseTo(native.at(-1)![0] / 72, 3);
	});
	it('records which end rows are curves or polylines', () => {
		expect(byName.get('curved-connector')!.geometry[0]!.ends).toEqual(['curve', 'curve']);
		expect(byName.get('polyline')!.geometry[0]!.ends).toEqual(['polyline', 'polyline']);
		expect(byName.get('lineto')!.geometry[0]!.ends).toBeUndefined();
		expect(byName.get('arc-cap0')!.geometry[0]!.ends).toBeUndefined();
	});
});

describe('layoutVisioArrowPath', () => {
	const small = visioFilledArrow(13, 2, 0.01)!;
	it('keeps the measured straight-line layout', () => {
		const layout = layoutVisioArrowPath('M 0 0 L 2 0', undefined, small)!;
		expect(layout.endSetback).toBeCloseTo(small.setback, 12);
		expect(endpoints(layout.path).at(-1)![0]).toBeCloseTo(2 - small.setback, 12);
	});
	it('cuts a routed line back along its last segment only', () => {
		const layout = layoutVisioArrowPath('M 0 0 L 1 0 L 1 1', small, small)!;
		const points = endpoints(layout.path);
		expect(points.at(-1)).toEqual([1, 1 - small.setback]);
		expect(points[0]![0]).toBeCloseTo(small.beginSetback, 12);
		expect(points[1]![0]).toBeCloseTo(small.setback, 12);
		// A last segment shorter than the setback keeps the end, with no setback.
		const short = layoutVisioArrowPath('M 0 0 L 1 0 L 1 0.01', undefined, small)!;
		expect(short).toEqual({ path: 'M 0 0 L 1 0 L 1 0.01', startSetback: 0, endSetback: 0 });
	});
	it('cuts a curve on the setback circle and keeps a stem toward the tip', () => {
		const layout = layoutVisioArrowPath('M 0 0 C 0 1 1 1 1 0', undefined, small)!;
		const points = endpoints(layout.path);
		const [cutX, cutY] = points.at(-2)!,
			[stemX, stemY] = points.at(-1)!;
		expect(Math.hypot(cutX - 1, cutY)).toBeCloseTo(small.setback, 9);
		expect(Math.hypot(stemX - 1, stemY)).toBeCloseTo(small.beginSetback, 9);
		// The stem lies on the chord from the cut to the tip.
		expect((cutX - 1) * stemY - cutY * (stemX - 1)).toBeCloseTo(0, 9);
		expect(layout.endSetback).toBe(small.beginSetback);
	});
	it('walks a curve drawn as many straight pieces when the row is a curve', () => {
		const pieces = Array.from({ length: 50 }, (_, i) => {
			const angle = (Math.PI * (i + 1)) / 50;
			return `L ${1 - Math.cos(angle)} ${Math.sin(angle)}`;
		}).join(' ');
		const path = `M 0 0 ${pieces}`;
		const layout = layoutVisioArrowPath(path, undefined, small, ['curve', 'curve'])!;
		const [cutX, cutY] = endpoints(layout.path).at(-2)!;
		expect(Math.hypot(cutX - 2, cutY)).toBeCloseTo(small.setback, 9);
		// Read as straight rows, the last piece is shorter than the setback and is not cut.
		expect(layoutVisioArrowPath(path, undefined, small)!.endSetback).toBe(0);
	});
	it('leaves a PolylineTo end whole with the glyph on its tip', () => {
		const path = 'M 0 0 L 1 0 L 1 1';
		expect(layoutVisioArrowPath(path, small, small, ['polyline', 'polyline'])).toEqual({
			path: 'M 0 0 L 1 0 L 1 1',
			startSetback: 0,
			endSetback: 0,
		});
	});
	it('keeps move-to gaps from line jumps', () => {
		const layout = layoutVisioArrowPath('M 0 0 L 1 0 M 1.1 0 L 2 0 L 2 1', undefined, small)!;
		expect(layout.path).toMatch(/^M 0 0 L 1 0 M 1.1 0 L 2 0 L 2 /);
	});
	it('keeps a closed outline whole, with both tips where it starts', () => {
		expect(layoutVisioArrowPath('M 0 0 L 1 0 L 1 1 Z', small, small)).toEqual({
			path: 'M 0 0 L 1 0 L 1 1 L 0 0',
			startSetback: 0,
			endSetback: 0,
		});
	});
	it.each([['M 0 0 L 1 0 Z M 0 1 L 1 1 Z'], ['M NaN 0 L 1 0 L 1 1'], ['L 1 0']])(
		'does not guess for %s',
		(path) => {
			expect(layoutVisioArrowPath(path, small, small)).toBeUndefined();
		},
	);
	it('passes over rows that repeat the end point', () => {
		const plain = layoutVisioArrowPath('M 0 0 L 1 0', small, small);
		for (const path of ['M 0 0 L 1 0 L 1 0 L 1 0', 'M 0 0 L 0 0 L 1 0', 'M 0 0 L 0 0 L 1 0 L 1 0'])
			expect(layoutVisioArrowPath(path, small, small)).toEqual(plain);
	});
	it('moves the glyph to a last part without extent, as to a stray move-to', () => {
		const stray = layoutVisioArrowPath('M 0 0 L 1 0 M 0.5 0.7', small, small);
		expect(layoutVisioArrowPath('M 0 0 L 1 0 M 0.5 0.7 L 0.5 0.7', small, small)).toEqual(stray);
		expect(visioArrowApart('M 0 0 L 1 0 M 0.5 0.7 L 0.5 0.7', 'end')).toBe(true);
		expect(visioArrowApart('M 0 0 L 1 0 M 0.5 0.7 L 0.5 0.7', 'start')).toBe(false);
		expect(visioArrowApart('M 0 0 L 1 0 M 1 0', 'end')).toBe(false);
	});
	it('turns the glyph of a stray move-to away from the next one', () => {
		const path = layoutVisioArrowPath('M 0 0 M 0 1 M 3 0 L 4 0', small, small)!.path;
		expect(path).toMatch(/^M 0 0 M 0 1 M 3 0 L /);
		const [a, b] = visioArrowPlacement(path, 'start', 0)!;
		expect([a, b]).toEqual([expect.closeTo(0), expect.closeTo(-1)]);
	});
	it('lays the glyphs of an arc that is too short for both as each would lie alone', () => {
		// Half a circle, 1.2 setbacks across.
		const [radius, across] = [0.6 * small.setback, 1.2 * small.setback];
		const arc = `M 0 0 A ${radius} ${radius} 0 0 1 ${across} 0`;
		const place = (side: 'start' | 'end', ...arrows: [typeof small | undefined, typeof small?]) => {
			const { path, startSetback, endSetback } = layoutVisioArrowPath(
				arc,
				...([arrows[0], arrows[1]] as const),
			)!;
			return visioArrowPlacement(path, side, side === 'start' ? startSetback : endSetback)!;
		};
		const near = (values: readonly number[]) => values.map((value) => expect.closeTo(value, 6));
		expect(place('start', small, small)).toEqual(near(place('start', small)));
		expect(place('end', small, small)).toEqual(near(place('end', undefined, small)));
		// The line stays whole.
		expect(layoutVisioArrowPath(arc, small, small)!.path).toContain(`L 0 0 ${arc.slice(6)} L `);
	});
});
