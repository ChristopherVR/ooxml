import {
	simplifyVisioRoute,
	visioCurvedRoute,
	type VisioRouteBox,
	type VisioRoutePoint,
} from './connector-route';
import { VISIO_ROUTE_CLEARANCE, routeCrossings } from './connector-route-avoid';
import { alignedVisioCurve } from './connector-curve-aligned';
import { cornerCurve, flattenCornerCurve } from './connector-curve-spans';
import {
	bounds,
	center,
	facingPath,
	simplePath,
	visioJog,
	walkSide,
	type VisioWalkEnd,
} from './connector-route-sides';

const EPSILON = 1e-9;
/** Below this gap Visio stops leaving a shape towards the other one across the gap. */
const CHANNEL = 2 * VISIO_ROUTE_CLEARANCE;

/**
 * The right-angle path Visio's walking glue draws between two ends when nothing is in the way,
 * from positions recorded in Visio 16 (`scripts/office/visio/record-visio-instance-connector.ps1`):
 *
 * - sides that face each other with the begin shape's middle inside the other's extent connect
 *   straight across, or with one jog close to the begin side when they are not level; an end on a
 *   side without connection points slides along it so that the line is straight, if the style
 *   lets it; in the other styles any two sides that share a part connect, and in the flowchart
 *   styles any two with a space between them;
 * - shapes that overlap in height, or sit closer in height than two clearances while well apart
 *   sideways, are left sideways and entered from below or above;
 * - otherwise the path leaves the begin shape up or down and enters the end shape from the side.
 *
 * Undefined when the shapes overlap, so the caller falls back to its general router.
 */
export function visioWalkPath(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	/** The routing style in effect. */
	style = 0,
): VisioRoutePoint[] | undefined {
	const a = bounds(begin),
		b = bounds(end);
	const from = center(begin),
		to = center(end);
	const gapX = Math.max(b.minX - a.maxX, a.minX - b.maxX),
		gapY = Math.max(b.minY - a.maxY, a.minY - b.maxY);
	if (gapX < -EPSILON && gapY < -EPSILON) return undefined;
	const sx = to.x >= from.x ? 1 : -1,
		sy = to.y >= from.y ? 1 : -1;
	let path: VisioRoutePoint[], level: VisioRoutePoint[] | undefined, simple: typeof level;
	const out = begin.leaves,
		into = end.leaves;
	const facing =
		out && into && Math.abs(out.x + into.x) < EPSILON && Math.abs(out.y + into.y) < EPSILON;
	// Two connection points on sides that face each other.
	if (facing && out.x * (to.x - from.x) > EPSILON) path = visioJog(from, to, true);
	else if (facing && out.y * (to.y - from.y) > EPSILON) path = visioJog(from, to, false);
	else if (gapX >= -EPSILON && (level = facingPath(begin, end, sx, 0, gapX, style))) path = level;
	else if (gapY >= -EPSILON && (level = facingPath(begin, end, 0, sy, gapY, style))) path = level;
	else if ((simple = simplePath(begin, end, sx, sy, gapX, gapY, style))) path = simple;
	else if (gapY < -EPSILON || (gapY < CHANNEL && gapX >= CHANNEL)) {
		const p = walkSide(begin, sx, 0);
		const q = walkSide(end, 0, p.y <= to.y ? -1 : 1);
		path = [p, { x: q.x, y: p.y }, q];
	} else {
		const p = walkSide(begin, 0, sy);
		const q = walkSide(end, -sx, 0);
		path = [p, { x: p.x, y: q.y }, q];
	}
	path = simplifyVisioRoute(path);
	return path.length >= 2 ? path : undefined;
}

/** Where the line from a shape's centre towards `target` leaves the shape's box. */
function exit(shape: NonNullable<VisioWalkEnd['shape']>, target: VisioRoutePoint): VisioRoutePoint {
	const o = shape.center;
	const dx = target.x - o.x,
		dy = target.y - o.y;
	let best = Infinity;
	for (const [index, p] of shape.corners.entries()) {
		const q = shape.corners[(index + 1) % shape.corners.length]!;
		const ex = q.x - p.x,
			ey = q.y - p.y;
		const det = dx * ey - dy * ex;
		if (Math.abs(det) <= EPSILON) continue;
		const t = ((p.x - o.x) * ey - (p.y - o.y) * ex) / det;
		const u = ((p.x - o.x) * dy - (p.y - o.y) * dx) / det;
		if (t > EPSILON && u >= -EPSILON && u <= 1 + EPSILON && t < best) best = t;
	}
	return Number.isFinite(best) ? { x: o.x + dx * best, y: o.y + dy * best } : o;
}
const straightEnd = (
	shape: NonNullable<VisioWalkEnd['shape']>,
	from: VisioRoutePoint,
): VisioRoutePoint => shape.drawnEnd?.(from) ?? exit(shape, from);

/**
 * The vertices of Visio's Dynamic connector between two ends for a route style, or undefined
 * when the simple path is blocked or the shapes overlap (the caller's router then takes over).
 * Straight (centre to centre) runs along the line that joins the middles, and ends on what the
 * shapes draw: the begin is placed first, and the end is looked for from there;
 * curved uses native two-span corner geometry between axis-aligned shapes, with
 * a general single-cubic fallback for other endpoints.
 */
export function visioWalkRoute(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	route: 'right-angle' | 'straight' | 'curved',
	obstacles: readonly VisioRouteBox[] = [],
	/** The routing style in effect for a right-angle line. */
	style = 0,
): VisioRoutePoint[] | undefined {
	if (route === 'straight') {
		const p = begin.shape ? straightEnd(begin.shape, center(end)) : begin.point!;
		const q = end.shape ? straightEnd(end.shape, p) : end.point!;
		return Math.hypot(q.x - p.x, q.y - p.y) > EPSILON ? [p, q] : undefined;
	}
	if (route === 'curved') {
		const aligned = alignedVisioCurve(begin, end);
		if (aligned && !routeCrossings(aligned, obstacles)) return aligned;
	}
	const path = visioWalkPath(begin, end, style);
	if (!path || routeCrossings(path, obstacles)) return undefined;
	if (route === 'right-angle') return path;
	// Native single-corner curves have five controls. Restrict this to axis-aligned
	// shape sides; fixed or rotated endpoints retain the general cubic router.
	if (
		path.length === 3 &&
		begin.shape &&
		end.shape &&
		[begin.shape, end.shape].every((shape) =>
			shape.sites.every(
				(site) => Math.abs(site.normal.x) < EPSILON || Math.abs(site.normal.y) < EPSILON,
			),
		)
	) {
		const curve = cornerCurve(path);
		if (obstacles.length) {
			// A corner's inward bow can intersect a box that misses both orthogonal legs.
			const sampled = flattenCornerCurve(curve);
			if (!sampled || routeCrossings(sampled, obstacles)) return undefined;
		}
		return curve;
	}
	const unit = (p: VisioRoutePoint, q: VisioRoutePoint): VisioRoutePoint => {
		const length = Math.hypot(q.x - p.x, q.y - p.y) || 1;
		return { x: (q.x - p.x) / length, y: (q.y - p.y) / length };
	};
	return visioCurvedRoute(
		{ point: path[0]!, normal: unit(path[0]!, path[1]!) },
		{ point: path.at(-1)!, normal: unit(path.at(-1)!, path.at(-2)!) },
	);
}
