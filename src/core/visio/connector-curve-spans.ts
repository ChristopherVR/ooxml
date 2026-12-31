import type { VisioRoutePoint } from './connector-route';
import { flattenNurbs } from './nurbs-flatten';

const mix = (a: VisioRoutePoint, b: VisioRoutePoint, t: number): VisioRoutePoint => ({
	x: a.x + (b.x - a.x) * t,
	y: a.y + (b.y - a.y) * t,
});

/** Native single-corner Dynamic connector: five controls and one internal cubic knot. */
export function cornerCurve(path: readonly VisioRoutePoint[]): VisioRoutePoint[] {
	const [begin, corner, end] = path as [VisioRoutePoint, VisioRoutePoint, VisioRoutePoint];
	return [begin, mix(begin, corner, 0.25), corner, mix(corner, end, 0.75), end];
}

/** Distances and compact knot values recorded from native Visio's corner curves. */
export function cornerCurveKnots(points: readonly VisioRoutePoint[]): [number, number] {
	const distance = (a: number, b: number) =>
		Math.hypot(points[b]!.x - points[a]!.x, points[b]!.y - points[a]!.y) / 3;
	const internal = distance(0, 3);
	return [internal, internal + distance(1, 4)];
}

/** Insert the internal knot twice to obtain exact, ordinary cubic Bezier spans. */
export function connectorCurveSpans(points: readonly VisioRoutePoint[]): VisioRoutePoint[][] {
	if (points.length === 4) return [[...points]];
	if (points.length !== 5) return [];
	const [internal, last] = cornerCurveKnots(points);
	const ratio = internal / last;
	const left = mix(points[1]!, points[2]!, ratio);
	const right = mix(points[2]!, points[3]!, ratio);
	const join = mix(left, right, ratio);
	return [
		[points[0]!, points[1]!, left, join],
		[join, right, points[3]!, points[4]!],
	];
}

/** The point at a fraction of the length of a nonempty polyline, and the way the line runs there. */
export function connectorPolylinePoint(
	points: readonly VisioRoutePoint[],
	fraction: number,
): VisioRoutePoint & { direction: VisioRoutePoint } {
	let direction = { x: 0, y: 0 };
	const lengths = points.slice(1).map((p, i) => Math.hypot(p.x - points[i]!.x, p.y - points[i]!.y));
	let remaining = lengths.reduce((sum, length) => sum + length, 0) * fraction;
	for (const [i, length] of lengths.entries()) {
		const from = points[i]!,
			to = points[i + 1]!;
		if (length > 0) direction = { x: (to.x - from.x) / length, y: (to.y - from.y) / length };
		if (remaining <= length && length > 0)
			return { ...mix(from, to, remaining / length), direction };
		remaining -= length;
	}
	return { ...points.at(-1)!, direction };
}

export const connectorPolylineMiddle = (points: readonly VisioRoutePoint[]): VisioRoutePoint => {
	const { x, y } = connectorPolylinePoint(points, 0.5);
	return { x, y };
};

/** Sample the native corner geometry for text placement and conservative collision checks. */
export function flattenCornerCurve(
	points: readonly VisioRoutePoint[],
): VisioRoutePoint[] | undefined {
	const [internal, last] = cornerCurveKnots(points);
	const flattened = flattenNurbs(
		points.map((p) => ({ ...p, weight: 1 })),
		[0, 0, 0, 0, internal, last, last, last, last],
		3,
		() => {},
		() => {},
	);
	return flattened ? [points[0]!, ...flattened.points] : undefined;
}

/** A saved curve (four or five control points) as a polyline. */
export function connectorCurveLine(
	points: readonly VisioRoutePoint[],
): readonly VisioRoutePoint[] | undefined {
	if (points.length === 5) return flattenCornerCurve(points);
	const flattened = flattenNurbs(
		points.map((p) => ({ ...p, weight: 1 })),
		[0, 0, 0, 0, 1, 1, 1, 1],
		3,
		() => {},
		() => {},
	);
	return flattened ? [points[0]!, ...flattened.points] : undefined;
}

/** Estimate the corner curve's arc midpoint using the shared bounded NURBS flattener. */
export function connectorCurveMiddle(points: readonly VisioRoutePoint[]): VisioRoutePoint {
	const spans = connectorCurveSpans(points);
	if (points.length === 5) {
		const flattened = flattenCornerCurve(points);
		if (flattened) return connectorPolylineMiddle(flattened);
		return mix(points[0]!, points.at(-1)!, 0.5);
	}
	const row = [...spans[0]!];
	for (let count = row.length - 1; count > 0; count--)
		for (let i = 0; i < count; i++) row[i] = mix(row[i]!, row[i + 1]!, 0.5);
	return row[0]!;
}
