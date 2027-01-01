import type { NurbsControl, NurbsPoint } from './nurbs';

// Each span of the curve is a Bezier, whose points de Boor's algorithm gives. Positive-weight rational
// Bezier curves stay inside the Euclidean control hull, so hull-to-segment distance bounds deviation.
// https://pages.mtu.edu/~shene/COURSES/cs3621/NOTES/spline/B-spline/bspline-curve-prop.html
// This remains floating-point approximation, not a numerical certification.
type Homogeneous = readonly [number, number, number];
/**
 * Takes work from what all curves of a drawing may take together. False where the drawing has none left:
 * the curve is then left out, before the work is done.
 */
export type CurveWork = (units: number) => boolean | void;
const CURVE_TOLERANCE = 0.0001;
/**
 * A curve with too many segments for that, such as a circle over a metre wide in a plan to scale, is
 * sampled more coarsely, up to this.
 */
const MAX_TOLERANCE = CURVE_TOLERANCE * 4 ** 8;
const MAX_WORK = 2_000_000;
const MAX_SEGMENTS = 2048;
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
	knots: readonly number[],
	degree: number,
	consume: () => void,
	consumeWork: CurveWork,
	periodic = false,
	from?: NurbsPoint,
	cubic = false,
): { points: NurbsPoint[]; tolerance: number } | undefined {
	let work = 0;
	const charge = (units: number) => {
		if (consumeWork(units) === false || (work += units) > MAX_WORK) throw failure;
	};
	try {
		charge(controls.length + knots.length);
		const points: Homogeneous[] = controls.map((p) => [p.x * p.weight, p.y * p.weight, p.weight]);
		/** A control point of the Bezier of a span, by de Boor: `ends` of its parameters are the end. */
		const bezierPoint = (span: number, ends: number): Homogeneous => {
			const row = points.slice(span - degree, span + 1);
			for (let r = 1; r <= degree; r++)
				for (let i = degree; i >= r; i--) {
					const low = knots[span - degree + i]!,
						high = knots[span + 1 + i - r]!;
					const alpha = ((r <= ends ? knots[span + 1]! : knots[span]!) - low) / (high - low);
					if (!Number.isFinite(alpha) || alpha < 0 || alpha > 1) throw failure;
					row[i] = blend(row[i - 1]!, row[i]!, alpha);
				}
			return row[degree]!;
		};
		const beziers: Homogeneous[][] = [];
		for (let span = degree; span < controls.length; span++) {
			charge(1);
			if (knots[span + 1]! <= knots[span]!) continue;
			charge((degree * (degree + 1) ** 2) / 2);
			beziers.push(Array.from({ length: degree + 1 }, (_, j) => bezierPoint(span, j)));
		}
		if (!beziers.length) return undefined;
		const startPoint = project(beziers[0]![0]!);
		// Visio moves the first point of a cubic Bezier. A curve of another kind it draws as lines.
		if (
			periodic &&
			from &&
			degree === 3 &&
			controls.every(({ weight }) => weight === controls[0]!.weight)
		) {
			const weight = beziers[0]![0]![2];
			beziers[0]![0] = [from.x * weight, from.y * weight, weight];
		}
		const maxOutput = periodic ? MAX_SEGMENTS + 1 : MAX_SEGMENTS;
		let output: NurbsPoint[] = [],
			tolerance = CURVE_TOLERANCE,
			/** How many of the Beziers are drawn. */
			done = 0;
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
				done += 2 ** -depth;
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
		for (;;) {
			output = periodic && !from ? [startPoint] : [];
			done = 0;
			try {
				for (const bezier of beziers) subdivide(bezier, 0);
				break;
			} catch (error) {
				if (error !== tooMany || tolerance >= MAX_TOLERANCE) throw error;
				// The segments grow with the root of the accuracy, so the part drawn tells how far it is off.
				const steps = Math.max(1, Math.floor(Math.log2(beziers.length / done)));
				tolerance = Math.min(MAX_TOLERANCE, tolerance * 4 ** steps);
			}
		}
		if (periodic && output.length < 2) return undefined;
		const last = periodic ? startPoint : controls.at(-1)!;
		output[output.length - 1] = { x: last.x, y: last.y };
		const drawn = (output.length - (periodic && !from ? 1 : 0)) / (cubic ? degree : 1);
		for (let i = 0; i < drawn; i++) consume();
		return { points: output, tolerance };
	} catch (error) {
		if (error === failure || error === tooMany) return undefined;
		throw error;
	}
}
