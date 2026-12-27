import type { VisioMatrix } from '../model';
import { parsePath } from '../../geometry/absolute-svg-path';

/** A box in inches, y up. */
export type VisioBox = readonly [left: number, bottom: number, right: number, top: number];

export const joinVisioBoxes = (a: VisioBox | undefined, b: VisioBox): VisioBox =>
	a ? [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])] : b;

/** A box widened by `x` and `y` on every side. */
export const padVisioBox = (box: VisioBox, x: number, y = x): VisioBox => [
	box[0] - x,
	box[1] - y,
	box[2] + x,
	box[3] + y,
];

/** The upright box around a box moved by `m`. */
export function moveVisioBox(box: VisioBox, [a, b, c, d, e, f]: VisioMatrix): VisioBox {
	let moved: VisioBox | undefined;
	for (const x of [box[0], box[2]])
		for (const y of [box[1], box[3]]) {
			const [px, py] = [a * x + c * y + e, b * x + d * y + f];
			moved = joinVisioBoxes(moved, [px, py, px, py]);
		}
	return moved!;
}

type Point = readonly [x: number, y: number];

/** Where a cubic turns on one axis: the values at its ends and at the parameters in between. */
function cubicRange(p: readonly [number, number, number, number]): number[] {
	const [p0, p1, p2, p3] = p;
	const values = [p0, p3];
	// The derivative is a t^2 + b t + c.
	const a = p3 - p0 + 3 * (p1 - p2),
		b = 2 * (p0 - 2 * p1 + p2),
		c = p1 - p0;
	const root = Math.sqrt(b * b - 4 * a * c);
	const turns = Math.abs(a) < 1e-12 ? [-c / b] : [(-b + root) / (2 * a), (-b - root) / (2 * a)];
	for (const t of turns)
		if (t > 0 && t < 1) {
			const u = 1 - t;
			values.push(u * u * u * p0 + 3 * u * t * (u * p1 + t * p2) + t * t * t * p3);
		}
	return values;
}

/**
 * The upright box around path data moved by `m`: where its curves reach, not where their control
 * points lie. `undefined` for data that draws nothing or cannot be read.
 */
export function visioPathBox(path: string, m: VisioMatrix): VisioBox | undefined {
	const [a, b, c, d, e, f] = m;
	const at = (x: number, y: number): Point => [a * x + c * y + e, b * x + d * y + f];
	let box: VisioBox | undefined;
	let from: Point = [0, 0],
		start = from;
	for (const segment of parsePath(path) ?? []) {
		if (segment.t === 'Z') {
			from = start;
			continue;
		}
		const to = at(segment.x, segment.y);
		if (segment.t === 'C') {
			const one = at(segment.x1, segment.y1),
				two = at(segment.x2, segment.y2);
			const xs = cubicRange([from[0], one[0], two[0], to[0]]),
				ys = cubicRange([from[1], one[1], two[1], to[1]]);
			box = joinVisioBoxes(box, [
				Math.min(...xs),
				Math.min(...ys),
				Math.max(...xs),
				Math.max(...ys),
			]);
		} else if (segment.t === 'L') box = joinVisioBoxes(box, [...from, ...from]);
		if (segment.t === 'M') start = to;
		else box = joinVisioBoxes(box, [...to, ...to]);
		from = to;
	}
	return box?.every(Number.isFinite) ? box : undefined;
}
