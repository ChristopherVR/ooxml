/** Paths as straight lines, for cutting: curves are divided until they lie within a tolerance. */
import type { Polyline } from '../geometry/stroke-outline';
import type { RegionPoint } from '../geometry/polygon-region';
import { apply, type Matrix } from './matrix';
import type { PdfPathSegment } from './page-content';

/** How far (points on the page) a line may lie from the curve it stands for. */
export const CURVE_TOLERANCE = 0.05;
/** The lines one curve becomes at most: enough for one across a page of several metres. */
const MAX_STEPS = 256;

/** How many equal steps keep a cubic within `tolerance` of its chords (its second derivative's bound). */
export function cubicSteps(points: readonly RegionPoint[], tolerance: number): number {
	const [a, b, c, d] = points as [RegionPoint, RegionPoint, RegionPoint, RegionPoint];
	const bend = Math.max(
		Math.hypot(a[0] - 2 * b[0] + c[0], a[1] - 2 * b[1] + c[1]),
		Math.hypot(b[0] - 2 * c[0] + d[0], b[1] - 2 * c[1] + d[1]),
	);
	return Math.min(MAX_STEPS, Math.max(1, Math.ceil(Math.sqrt((0.75 * bend) / tolerance) || 1)));
}

/** The point of a cubic at `t`. */
export function cubicAt(points: readonly RegionPoint[], t: number): RegionPoint {
	const u = 1 - t;
	const weights = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t];
	let [x, y] = [0, 0];
	for (const [index, weight] of weights.entries()) {
		x += weight * points[index]![0];
		y += weight * points[index]![1];
	}
	return [x, y];
}

/** The subpaths of `segments` mapped by `m`, each as one line. */
export function pathLines(
	segments: readonly PdfPathSegment[],
	m: Matrix,
	tolerance: number,
): Polyline[] {
	const out: { points: RegionPoint[]; closed: boolean }[] = [];
	for (const segment of segments) {
		const line = out.at(-1);
		if (segment.op === 'Z') {
			if (line) line.closed = true;
			continue;
		}
		const end = apply(m, segment.x, segment.y);
		if (!line || segment.op === 'M') out.push({ points: [end], closed: false });
		else if (segment.op !== 'C') line.points.push(end);
		else {
			const curve = [
				line.points.at(-1)!,
				apply(m, segment.x1, segment.y1),
				apply(m, segment.x2, segment.y2),
				end,
			];
			const steps = cubicSteps(curve, tolerance);
			for (let step = 1; step < steps; step++) line.points.push(cubicAt(curve, step / steps));
			line.points.push(end);
		}
	}
	return out;
}
