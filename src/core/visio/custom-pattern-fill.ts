import type { VisioPatternPaint, VisioShape } from './model';
import { parsePath } from '../geometry/absolute-svg-path';
import { PatternLimit, spend, type PatternBudget } from './custom-pattern-budget';
import { boxOf, NO_BOX, type Box, type Placement } from './custom-pattern-outline';
import { patternPaints, picturePaints, type PatternInks } from './custom-pattern-paint';
import { MAX_FITTED } from './custom-pattern-gradient';
import type { PatternSource } from './custom-pattern-source';

/** How a fill pattern covers the shape: the PatternFlags of its master. */
const CENTRE = 4096;
const STRETCH = 8192;
export const SCALED_FILL = 16_384;

/** The boxes around all sections a shape shows and around those it fills, in its own coordinates. */
export interface SectionBoxes {
	all: Box;
	filled: Box;
}
const around = (a: Box, b: Box): Box => [
	Math.min(a[0], b[0]),
	Math.min(a[1], b[1]),
	Math.max(a[2], b[2]),
	Math.max(a[3], b[3]),
];
export function sectionBoxes(shape: VisioShape, budget: PatternBudget): SectionBoxes {
	let [all, filled]: [Box, Box] = [NO_BOX, NO_BOX];
	for (const geometry of shape.geometry) {
		const segments = parsePath(geometry.path) ?? [];
		// Much quicker than a sample of a line.
		spend(budget, 'work', Math.ceil(segments.length / 8));
		const box = boxOf(segments);
		all = around(all, box);
		if (geometry.fill) filled = around(filled, box);
	}
	return { all, filled };
}

/**
 * The repeats of a fill pattern over all a shape fills, which the painter clips to that area. Measured in Visio 16:
 * the repeats start at the lower left of the box around all sections the shape shows, filled or not, and
 * turn and flip with the shape; a centred pattern is drawn once in the middle of that box; a stretched
 * one once, just large enough to cover it without losing its proportions. Repeats are not cut at their
 * own region, so a pen on its edge is drawn whole; but none starts left of or below the box, whatever
 * would reach into it. A picture covers the whole region, and nothing else of the master is painted.
 */
export function fillPatternPaints(
	source: PatternSource,
	boxes: SectionBoxes,
	scale: number,
	inks: PatternInks,
	budget: PatternBudget,
): VisioPatternPaint[] {
	const { width, height, flags, picture } = source;
	const [w, h] = [width * scale, height * scale];
	const [left, bottom, right, top] = boxes.all;
	const box = boxes.filled;
	if (!(box[0] <= box[2])) return [];
	if (flags & (CENTRE | STRETCH)) {
		const size =
			flags & STRETCH ? Math.max((right - left) / width, (top - bottom) / height) : scale;
		const [x, y] = [(left + right - width * size) / 2, (bottom + top - height * size) / 2];
		const matrix = [size, 0, 0, size, x, y] as const;
		if (picture) return picturePaints(picture, matrix, [width, height], budget);
		return patternPaints(source, [{ matrix }], inks, budget);
	}
	if (picture) {
		const repeats = [Math.ceil((box[2] - left) / w), Math.ceil((box[3] - bottom) / h)] as const;
		// The painter repeats it, but a page of specks is slow to draw.
		if (!(repeats[0] * repeats[1] <= budget.nodes)) throw new PatternLimit();
		if (inks.solid?.apart && repeats[0] * repeats[1] <= MAX_FITTED)
			return Array.from({ length: repeats[0] * repeats[1] }, (_, at) => {
				const [i, j] = [at % repeats[0], Math.floor(at / repeats[0])];
				const matrix = [scale, 0, 0, scale, left + i * w, bottom + j * h] as const;
				return picturePaints(picture, matrix, [width, height], budget, [1, 1], 0.008 / scale);
			}).flat();
		if (inks.solid?.apart) inks.approximate();
		const matrix = [scale, 0, 0, scale, left, bottom] as const;
		return picturePaints(picture, matrix, [width, height], budget, repeats);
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
	const first = (low: number, high: number, step: number) =>
		Math.max(0, Math.ceil((low - high) / step + 1e-9));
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
