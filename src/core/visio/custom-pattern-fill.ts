import type { VisioGeometry, VisioPatternPaint, VisioShape } from './model';
import { parsePath } from '../geometry/absolute-svg-path';
import { PatternLimit, spend, type PatternBudget } from './custom-pattern-budget';
import { boxOf, NO_BOX, type Box, type Placement } from './custom-pattern-outline';
import { patternPaints, type PatternInks } from './custom-pattern-paint';
import type { PatternSource } from './custom-pattern-source';

/** How a fill pattern covers the shape: the PatternFlags of its master. */
const CENTRE = 4096;
const STRETCH = 8192;
export const SCALED_FILL = 16_384;

/** The boxes around each section a shape shows and around all of them, in its own coordinates. */
export interface SectionBoxes {
	all: Box;
	of: ReadonlyMap<VisioGeometry, Box>;
}
export function sectionBoxes(shape: VisioShape, budget: PatternBudget): SectionBoxes {
	const of = new Map<VisioGeometry, Box>();
	let [left, bottom, right, top] = NO_BOX;
	for (const geometry of shape.geometry) {
		const segments = parsePath(geometry.path) ?? [];
		// Much quicker than a sample of a line.
		spend(budget, 'work', Math.ceil(segments.length / 8));
		const box = boxOf(segments);
		of.set(geometry, box);
		left = Math.min(left, box[0]);
		bottom = Math.min(bottom, box[1]);
		right = Math.max(right, box[2]);
		top = Math.max(top, box[3]);
	}
	return { all: [left, bottom, right, top], of };
}

/**
 * The repeats of a fill pattern over one outline, which the painter clips to it. Measured in Visio 16:
 * the repeats start at the lower left of the box around all sections the shape shows, filled or not, and
 * turn and flip with the shape; a centred pattern is drawn once in the middle of that box; a stretched
 * one once, just large enough to cover it without losing its proportions. Repeats are not cut at their
 * own region, so a pen on its edge is drawn whole.
 */
export function fillPatternPaints(
	source: PatternSource,
	boxes: SectionBoxes,
	geometry: VisioGeometry,
	scale: number,
	inks: PatternInks,
	budget: PatternBudget,
): VisioPatternPaint[] {
	const { width, height, flags } = source;
	const [w, h] = [width * scale, height * scale];
	const [left, bottom, right, top] = boxes.all;
	const box = boxes.of.get(geometry);
	if (!box || !(box[0] <= box[2])) return [];
	if (flags & (CENTRE | STRETCH)) {
		const size =
			flags & STRETCH ? Math.max((right - left) / width, (top - bottom) / height) : scale;
		const [x, y] = [(left + right - width * size) / 2, (bottom + top - height * size) / 2];
		return patternPaints(source, [{ matrix: [size, 0, 0, size, x, y] }], inks, budget);
	}
	if (!source.items.length) return [];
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
	const [i0, i1] = [first(box[0] - left, reach[2], w), last(box[2] - left, reach[0], w)];
	const [j0, j1] = [first(box[1] - bottom, reach[3], h), last(box[3] - bottom, reach[1], h)];
	const count = Math.max(0, i1 - i0 + 1) * Math.max(0, j1 - j0 + 1);
	if (!(count * source.nodes <= Math.min(budget.nodes, budget.work))) throw new PatternLimit();
	const places: Placement[] = [];
	for (let j = j0; j <= j1; j++)
		for (let i = i0; i <= i1; i++)
			places.push({ matrix: [scale, 0, 0, scale, left + i * w, bottom + j * h] });
	return patternPaints(source, places, inks, budget);
}
