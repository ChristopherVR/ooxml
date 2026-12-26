import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parsePath } from '../geometry/absolute-svg-path';
import { layoutVisioArrowPath, visioArrowPlacement, visioDrawsArrowheads } from './arrow-path';
import { visioFilledArrow } from './filled-arrow';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import evidence from './__fixtures__/arrow-sizes-native.json';

type Xy = [number, number];
const points = (path: string): Xy[] =>
	(parsePath(path) ?? []).flatMap((s): Xy[] => (s.t === 'Z' ? [] : [[s.x, s.y]]));

/** The ink box of a shape as we lay it out: left, bottom, right, top from the start of its line. */
function inkBox(shape: VisioShape): number[] {
	const { style } = shape;
	const all: Xy[] = [];
	let origin: Xy = [0, 0];
	for (const geometry of shape.geometry) {
		let d = geometry.path;
		origin = shape.nameU?.includes('ellipse') ? [0, shape.height / 2] : points(d)[0]!;
		const heads: Xy[] = [];
		if (visioDrawsArrowheads(geometry)) {
			const start = visioFilledArrow(style.startArrow, style.startArrowSize!, style.lineWidth);
			const end = visioFilledArrow(style.endArrow, style.endArrowSize!, style.lineWidth);
			const layout = layoutVisioArrowPath(d, start, end, geometry.ends);
			d = layout?.path ?? d;
			for (const [side, arrow, setback] of [
				['start', start, layout?.startSetback],
				['end', end, layout?.endSetback],
			] as const) {
				if (!arrow) continue;
				const [a, b, c, e, x, y] = visioArrowPlacement(d, side, setback ?? 0)!;
				for (const [px, py] of points(arrow.path))
					heads.push([a * px + c * py + x, b * px + e * py + y]);
			}
		}
		const half = style.lineWidth / 2;
		for (const [x, y] of points(d)) all.push([x - half, y - half], [x + half, y + half]);
		all.push(...heads);
	}
	const xs = all.map(([x]) => x - origin[0]),
		ys = all.map(([, y]) => y - origin[1]);
	return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

describe('arrowheads in the Visio 16 PNG export', async () => {
	const url = new URL('./__fixtures__/arrow-sizes-native.vsdx', import.meta.url);
	const model = await parseVsdx(new Uint8Array(readFileSync(url)));
	it.each(evidence.cases)('$name covers the same area', (row) => {
		const page = model.pages.find((entry) => entry.name === row.page)!;
		const box = inkBox(page.shapes.find((shape) => shape.nameU === row.name)!);
		// Two hundredths of an inch would pass a doubled glyph; a pixel or two and the line cap do not.
		const sides = row.name.includes('ellipse') ? [0, 2] : [0, 1, 2, 3];
		for (const side of sides) expect(Math.abs(box[side]! - row.ink[side]!)).toBeLessThan(0.01);
	});
	it('draws none where the section can be filled or has no extent', () => {
		expect(visioDrawsArrowheads({ path: 'M 0 0 L 1 0', fill: true })).toBe(false);
		expect(visioDrawsArrowheads({ path: 'M 0 0 L 0 0', fill: false })).toBe(false);
		expect(visioDrawsArrowheads({ path: 'M 0 0 L 1 0', fill: false })).toBe(true);
	});
	it('closes the last part of an outline without a line back to an earlier part', () => {
		const arrow = visioFilledArrow(4, 2, 0.01)!;
		const layout = layoutVisioArrowPath('M 0 0 L 1 0 M 0.8 0.4 L 1 0.6 L 0.6 0.6 Z', arrow, arrow)!;
		expect(points(layout.path).at(-1)).toEqual([0.8, 0.4]);
		expect(points(layout.path)).toHaveLength(6);
	});
	it('places a glyph on a stray move-to, turned away from the line', () => {
		const end = visioArrowPlacement('M 0 0 L 1 0 M 1 0.5', 'end', 0)!;
		expect(end.map((value) => value + 0)).toEqual([0, 1, -1, 0, 1, 0.5]);
		const start = visioArrowPlacement('M 0 -1 M 0 0 L 1 0', 'start', 0)!;
		expect(start.map((value) => value + 0)).toEqual([0, -1, 1, 0, 0, -1]);
		expect(visioArrowPlacement('M 0 0 L 1 0 L 1 1 Z', 'end', 0)).toBeUndefined();
	});
	it('moves the glyph of an end whose move-to lies elsewhere and leaves the line whole there', () => {
		const arrow = visioFilledArrow(4, 2, 0.01)!;
		const layout = layoutVisioArrowPath('M 0 0 L 1 0 M 0.5 0.4', arrow, arrow)!;
		expect(layout.path).toMatch(/L 1 0 M 0\.5 0\.4$/);
		expect(layout.startSetback).toBeGreaterThan(0);
		expect(layout.endSetback).toBe(0);
	});
});
