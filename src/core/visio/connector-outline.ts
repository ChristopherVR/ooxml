import { svgArcCenter } from '../geometry/svg-path-curves';
import { tokenizeSvgPath } from '../geometry/svg-path-tokens';
import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import type { VisioMatrix } from './model';

/** One drawn path of a glued shape or of a member of it: local path data and where it lies on the page. */
export interface VisioOutline {
	readonly path: string;
	readonly transform: VisioMatrix;
	/** Whether it bounds an area, and which shape of a group has it, where that was read. */
	readonly fill?: boolean;
	readonly owner?: number;
}

const EPSILON = 1e-9;
/** A curve is cut into this many pieces to find where it changes sides of the line. */
const PIECES = 24;
const HALVINGS = 48;

/** Calls `hit` with the place, along the line `from + t * (dx, dy)`, of each crossing with the path. */
function crossings(
	path: string,
	from: VisioRoutePoint,
	dx: number,
	dy: number,
	hit: (t: number) => void,
): void {
	const length = Math.hypot(dx, dy);
	const side = (p: VisioRoutePoint) => ((p.x - from.x) * dy - (p.y - from.y) * dx) / length;
	const along = (p: VisioRoutePoint) =>
		hit(((p.x - from.x) * dx + (p.y - from.y) * dy) / (length * length));
	const line = (p: VisioRoutePoint, q: VisioRoutePoint) => {
		const a = side(p),
			b = side(q);
		// An edge on the line counts with both its ends, as does one that only touches it.
		if (Math.abs(a) <= EPSILON) along(p);
		if (Math.abs(b) <= EPSILON) along(q);
		else if (Math.abs(a) > EPSILON && a < 0 !== b < 0) {
			const u = a / (a - b);
			along({ x: p.x + (q.x - p.x) * u, y: p.y + (q.y - p.y) * u });
		}
	};
	/** A curve by its parameter from 0 to 1. */
	const curve = (at: (u: number) => VisioRoutePoint) => {
		let before = 0,
			a = side(at(0));
		if (Math.abs(a) <= EPSILON) along(at(0));
		for (let piece = 1; piece <= PIECES; piece++) {
			const after = piece / PIECES,
				b = side(at(after));
			if (Math.abs(b) <= EPSILON) along(at(after));
			else if (Math.abs(a) > EPSILON && a < 0 !== b < 0) {
				let low = before,
					high = after;
				for (let i = 0; i < HALVINGS; i++) {
					const middle = (low + high) / 2;
					if (side(at(middle)) < 0 === a < 0) low = middle;
					else high = middle;
				}
				along(at(low));
			}
			before = after;
			a = b;
		}
	};
	let start = { x: 0, y: 0 },
		point = start;
	// `geometry.ts` writes absolute M, L, Q, C, A and Z only.
	for (const { type, values } of tokenizeSvgPath(path)) {
		const at = (index: number) => ({ x: values[index]!, y: values[index + 1]! });
		if (type === 'Z') {
			line(point, start);
			point = start;
			continue;
		}
		const p = point,
			q = at(values.length - 2);
		if (!Number.isFinite(q.x) || !Number.isFinite(q.y)) return;
		if (type === 'M') start = q;
		else if (type === 'Q' || type === 'C') {
			const b = at(0),
				c = type === 'C' ? at(2) : b;
			// A quadratic curve as the cubic one it equals.
			const [one, two] =
				type === 'C'
					? [b, c]
					: [p, q].map((end) => ({
							x: end.x + ((b.x - end.x) * 2) / 3,
							y: end.y + ((b.y - end.y) * 2) / 3,
						}));
			curve((u) => {
				const v = 1 - u;
				const weights = [v * v * v, 3 * v * v * u, 3 * v * u * u, u * u * u] as const;
				const mix = (axis: 'x' | 'y') =>
					weights[0] * p[axis] +
					weights[1] * one![axis] +
					weights[2] * two![axis] +
					weights[3] * q[axis];
				return { x: mix('x'), y: mix('y') };
			});
		} else {
			const [rx, ry, turn, large, sweep] = values as [number, number, number, number, number];
			const arc = type === 'A' && svgArcCenter(p, rx, ry, turn, !!large, !!sweep, q);
			if (!arc) line(p, q);
			else
				curve((u) => {
					const angle = arc.theta1 + arc.deltaTheta * u;
					const x = arc.rx * Math.cos(angle),
						y = arc.ry * Math.sin(angle);
					return {
						x: arc.cx + arc.cosPhi * x - arc.sinPhi * y,
						y: arc.cy + arc.sinPhi * x + arc.cosPhi * y,
					};
				});
		}
		point = q;
	}
}

/**
 * Where a straight connector that comes from `from` ends on a shape it is glued to as a whole,
 * recorded in Visio 16 (`scripts/office/visio/record-visio-straight-glue.ps1`). The line runs through
 * the middle of the shape, `through`. It ends at the first outline it meets, the members of a group
 * included and also beyond the middle, or at the middle when it meets none. A line that starts within
 * `box`, the page box of the shape, ends at the last outline instead.
 */
export function visioOutlineEnd(
	outlines: readonly VisioOutline[],
	from: VisioRoutePoint,
	through: VisioRoutePoint,
	box: VisioRouteBox,
): VisioRoutePoint {
	const dx = through.x - from.x,
		dy = through.y - from.y;
	if (Math.hypot(dx, dy) <= EPSILON) return through;
	const inside =
		from.x >= box.minX && from.x <= box.maxX && from.y >= box.minY && from.y <= box.maxY;
	let best: number | undefined;
	for (const { path, transform } of outlines) {
		const [a, b, c, d, e, f] = transform;
		const det = a * d - b * c;
		if (!Number.isFinite(det) || Math.abs(det) < 1e-12) continue;
		// The same line in the frame of the path, where a place along it keeps its number.
		const x = from.x - e,
			y = from.y - f;
		crossings(
			path,
			{ x: (d * x - c * y) / det, y: (a * y - b * x) / det },
			(d * dx - c * dy) / det,
			(a * dy - b * dx) / det,
			(t) => {
				if (best === undefined || (inside ? t > best : t < best)) best = t;
			},
		);
	}
	return best === undefined ? through : { x: from.x + dx * best, y: from.y + dy * best };
}
