import type { VisioPatternPaint, VisioShape } from './model';
import {
	PatternLimit,
	type Box,
	type PatternBudget,
	type Placement,
} from './custom-pattern-outline';
import { patternPaints, type PatternInks } from './custom-pattern-paint';
import { lineRows } from './custom-pattern-path';
import type { PatternSource } from './custom-pattern-source';

/** How a fill pattern covers the shape: the PatternFlags of its master. */
const CENTRE = 4096;
const STRETCH = 8192;
export const SCALED_FILL = 16_384;

function extent(path: string): Box | undefined {
	const x: number[] = [],
		y: number[] = [];
	for (const row of lineRows(path).flat())
		for (const { p0, p1 } of row.intervals) {
			x.push(p0[0], p1[0]);
			y.push(p0[1], p1[1]);
		}
	const least = (values: number[]) => values.reduce((a, b) => Math.min(a, b), Infinity);
	const most = (values: number[]) => values.reduce((a, b) => Math.max(a, b), -Infinity);
	return x.length ? [least(x), least(y), most(x), most(y)] : undefined;
}

/**
 * The repeats of a fill pattern over one outline, which the painter clips to it. Measured in Visio 16:
 * the repeats start at the lower left of the shape and turn and flip with it; a centred pattern is
 * drawn once in the middle; a stretched one once, just large enough to cover the
 * shape without losing its proportions. Repeats are not cut at their
 * own region, so a pen on its edge is drawn whole.
 */
export function fillPatternPaints(
	source: PatternSource,
	shape: Pick<VisioShape, 'width' | 'height'>,
	path: string,
	scale: number,
	inks: PatternInks,
	budget: PatternBudget,
): VisioPatternPaint[] {
	const { width, height, flags } = source;
	const [w, h] = [width * scale, height * scale];
	if (flags & (CENTRE | STRETCH)) {
		const size = flags & STRETCH ? Math.max(shape.width / width, shape.height / height) : scale;
		const [x, y] = [(shape.width - width * size) / 2, (shape.height - height * size) / 2];
		return patternPaints(source, [{ matrix: [size, 0, 0, size, x, y] }], inks, budget);
	}
	const box = extent(path);
	if (!box || !source.items.length) return [];
	// How far one repeat reaches, pens included.
	const reach = [Infinity, Infinity, -Infinity, -Infinity] as [number, number, number, number];
	for (const { segments, stroke, style } of source.items) {
		const pen = stroke ? (style.lineWidth || inks.pen || 0.02) / 2 : 0;
		for (const segment of segments) {
			if (segment.t === 'Z') continue;
			const x = [segment.x],
				y = [segment.y];
			if (segment.t === 'C') {
				x.push(segment.x1, segment.x2);
				y.push(segment.y1, segment.y2);
			}
			reach[0] = Math.min(reach[0], Math.min(...x) * scale - pen);
			reach[1] = Math.min(reach[1], Math.min(...y) * scale - pen);
			reach[2] = Math.max(reach[2], Math.max(...x) * scale + pen);
			reach[3] = Math.max(reach[3], Math.max(...y) * scale + pen);
		}
	}
	const first = (low: number, high: number, step: number) => Math.ceil((low - high) / step + 1e-9);
	const last = (high: number, low: number, step: number) => Math.floor((high - low) / step - 1e-9);
	const [i0, i1] = [first(box[0], reach[2], w), last(box[2], reach[0], w)];
	const [j0, j1] = [first(box[1], reach[3], h), last(box[3], reach[1], h)];
	const count = Math.max(0, i1 - i0 + 1) * Math.max(0, j1 - j0 + 1);
	if (!(count * source.nodes <= budget.nodes)) throw new PatternLimit();
	const places: Placement[] = [];
	for (let j = j0; j <= j1; j++)
		for (let i = i0; i <= i1; i++) places.push({ matrix: [scale, 0, 0, scale, i * w, j * h] });
	return patternPaints(source, places, inks, budget);
}
