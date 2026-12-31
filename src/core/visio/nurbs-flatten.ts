import type { NurbsControl, NurbsPoint } from './nurbs';

// Knot insertion preserves the curve. Positive-weight rational Bezier curves stay
// inside the Euclidean control hull, so hull-to-segment distance bounds deviation.
// https://pages.mtu.edu/~shene/COURSES/cs3621/NOTES/spline/NURBS-knot-insert.html
// https://pages.mtu.edu/~shene/COURSES/cs3621/NOTES/spline/B-spline/bspline-curve-prop.html
// This remains floating-point approximation, not a numerical certification.
type Homogeneous = readonly [number, number, number];
const CURVE_TOLERANCE = 0.0001;
/**
 * A curve with too many segments for that, such as a circle over a metre wide in a plan to scale, is
 * sampled more coarsely in steps, up to this.
 */
const MAX_TOLERANCE = CURVE_TOLERANCE * 4 ** 8;
const MAX_WORK = 2_000_000;
const MAX_SEGMENTS = 2048;
const MAX_REFINED_CONTROLS = 6400;
const MAX_DEPTH = 20;
const failure = Symbol('curve-limit');
const tooMany = Symbol('curve-segments');
const project = (p: Homogeneous): NurbsPoint => ({ x: p[0] / p[2], y: p[1] / p[2] });
function blend(a: Homogeneous, b: Homogeneous, t: number): Homogeneous {
	return [(1 - t) * a[0] + t * b[0], (1 - t) * a[1] + t * b[1], (1 - t) * a[2] + t * b[2]];
}
function distance(p: NurbsPoint, a: NurbsPoint, b: NurbsPoint): number {
	const dx = b.x - a.x,
		dy = b.y - a.y,
		squared = dx * dx + dy * dy;
	const t = squared ? Math.max(0, Math.min(1, ((p.x - a.x) * dx + (p.y - a.y) * dy) / squared)) : 0;
	return Math.hypot(p.x - a.x - t * dx, p.y - a.y - t * dy);
}
/**
 * Private numeric kernel. Inputs must already satisfy normalizedNurbs validation. A periodic curve that
 * goes on from the point `from` starts there, bent as Visio 16 bends it, and does not close itself.
 * With `cubic`, for a curve of degree 3 without weights, the result is the exact curve: the two control
 * points and the end of each Bezier, and not the points of line segments.
 */
export function flattenNurbs(
	controls: readonly NurbsControl[],
	sourceKnots: readonly number[],
	degree: number,
	consume: () => void,
	consumeWork: (units: number) => void,
	periodic = false,
	from?: NurbsPoint,
	cubic = false,
	tolerance = CURVE_TOLERANCE,
): { points: NurbsPoint[]; tolerance: number } | undefined {
	let work = 0;
	const charge = (units: number) => {
		consumeWork(units);
		if ((work += units) > MAX_WORK) throw failure;
	};
	try {
		charge(controls.length + sourceKnots.length);
		let points: Homogeneous[] = controls.map((p) => [p.x * p.weight, p.y * p.weight, p.weight]);
		let knots = [...sourceKnots];
		const uStart = sourceKnots[degree]!;
		const uEnd = sourceKnots[controls.length]!;
		// Expand each active knot to degree multiplicity. Refined spans are Beziers.
		// Periodic curves also refine their domain endpoints uStart and uEnd.
		const refineKnots = periodic
			? [...new Set(knots.slice(degree, -degree))]
			: [...new Set(knots.slice(degree + 1, -degree - 1))];
		for (const u of refineKnots) {
			charge(knots.length);
			let multiplicity = knots.filter((k) => k === u).length;
			while (multiplicity < degree) {
				charge(points.length + knots.length + degree * 4);
				if (points.length >= MAX_REFINED_CONTROLS) throw failure;
				let span = degree;
				const maxSpan = periodic ? knots.length - 2 : points.length - 1;
				while (span < maxSpan && knots[span + 1]! <= u) span++;
				const next: Homogeneous[] = new Array(points.length + 1);
				for (let i = 0; i <= span - degree; i++) next[i] = points[i]!;
				for (let i = span - multiplicity; i < points.length; i++) next[i + 1] = points[i]!;
				for (let i = span - degree + 1; i <= span - multiplicity; i++) {
					const alpha = (u - knots[i]!) / (knots[i + degree]! - knots[i]!);
					if (!Number.isFinite(alpha) || alpha < 0 || alpha > 1) throw failure;
					next[i] = blend(points[i - 1]!, points[i]!, alpha);
				}
				knots = [...knots.slice(0, span + 1), u, ...knots.slice(span + 1)];
				points = next;
				multiplicity++;
			}
		}
		const output: NurbsPoint[] = [];
		const maxOutput = periodic ? MAX_SEGMENTS + 1 : MAX_SEGMENTS;
		const subdivide = (h: readonly Homogeneous[], depth: number): void => {
			charge(h.length);
			const p = h.map(project),
				a = p[0]!,
				b = p.at(-1)!;
			if (
				p.some(
					(q) =>
						!Number.isFinite(q.x) ||
						!Number.isFinite(q.y) ||
						Math.abs(q.x) > 1e9 ||
						Math.abs(q.y) > 1e9,
				)
			)
				throw failure;
			if (cubic) {
				output.push(...p.slice(1));
				return;
			}
			const flat = p.every((q) => distance(q, a, b) <= tolerance);
			// Retain at least four segments per span for consistent existing rendering.
			if (depth >= 2 && flat) {
				if (output.length >= maxOutput) throw tooMany;
				output.push(b);
				return;
			}
			if (depth >= MAX_DEPTH) throw failure;
			charge(h.length * h.length);
			const row = [...h],
				left: Homogeneous[] = [row[0]!],
				right: Homogeneous[] = [row.at(-1)!];
			for (let count = row.length - 1; count > 0; count--) {
				for (let i = 0; i < count; i++) row[i] = blend(row[i]!, row[i + 1]!, 0.5);
				left.push(row[0]!);
				right.push(row[count - 1]!);
			}
			subdivide(left, depth + 1);
			subdivide(right.reverse(), depth + 1);
		};
		let startPoint: NurbsPoint | undefined;
		for (let span = degree; span < points.length; span++) {
			charge(1);
			if (
				knots[span + 1]! > knots[span]! &&
				(!periodic || (knots[span]! >= uStart && knots[span + 1]! <= uEnd))
			) {
				const segment = points.slice(span - degree, span + 1);
				if (periodic && !startPoint) {
					const first = project(segment[0]!);
					if (
						!Number.isFinite(first.x) ||
						!Number.isFinite(first.y) ||
						Math.abs(first.x) > 1e9 ||
						Math.abs(first.y) > 1e9
					)
						throw failure;
					startPoint = first;
					if (!from) output.push(first);
					// Visio moves the first point of a cubic Bezier. A curve of another kind it draws as lines.
					else if (degree === 3 && controls.every(({ weight }) => weight === controls[0]!.weight)) {
						const weight = segment[0]![2];
						segment[0] = [from.x * weight, from.y * weight, weight];
					}
				}
				subdivide(segment, 0);
			}
		}
		if (output.length) {
			if (periodic) {
				if (output.length < 2 || !startPoint) return undefined;
				output[output.length - 1] = { x: startPoint.x, y: startPoint.y };
			} else {
				const last = controls.at(-1)!;
				output[output.length - 1] = { x: last.x, y: last.y };
			}
		}
		const drawn = (output.length - (periodic && !from ? 1 : 0)) / (cubic ? degree : 1);
		for (let i = 0; i < drawn; i++) consume();
		return output.length ? { points: output, tolerance } : undefined;
	} catch (error) {
		if (error === tooMany && tolerance < MAX_TOLERANCE)
			return flattenNurbs(
				controls,
				sourceKnots,
				degree,
				consume,
				consumeWork,
				periodic,
				from,
				cubic,
				tolerance * 4,
			);
		if (error === failure || error === tooMany) return undefined;
		throw error;
	}
}
