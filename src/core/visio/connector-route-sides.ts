import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import { VISIO_ROUTE_CLEARANCE } from './connector-route-avoid';

// The sides over which a connector joins two shapes, by the routing style in effect.

/** One end of a connector for walking glue: a glued shape (its sides) or a fixed point. */
export interface VisioWalkEnd {
	/** A fixed end: an unglued point or a connection point. */
	point?: VisioRoutePoint;
	/** The side a connection point lies on, as its outward direction along a page axis. */
	leaves?: VisioRoutePoint;
	/** The box of the shape a connection point belongs to. */
	of?: VisioRouteBox;
	/** A dynamically glued shape: its side midpoints with outward normals, bounds and corners. */
	shape?: {
		sites: readonly { point: VisioRoutePoint; normal: VisioRoutePoint }[];
		bounds: VisioRouteBox;
		center: VisioRoutePoint;
		corners: readonly VisioRoutePoint[];
		/** The shape has no connection points, so a glued end floats along its side. */
		floating?: boolean;
		/** Where a straight connector from a point ends on what the shape draws; its box when not known. */
		drawnEnd?: (
			from: VisioRoutePoint,
			/** A point of the line inside the shape; its middle when left out. */
			through?: VisioRoutePoint,
		) => VisioRoutePoint | undefined;
	};
}

const EPSILON = 1e-9;
/** A jog between two sides that face each other turns this share of the way across, at most a clearance. */
const JOG = 0.3125;

export const bounds = (end: VisioWalkEnd): VisioRouteBox =>
	end.shape?.bounds ?? {
		minX: end.point!.x,
		maxX: end.point!.x,
		minY: end.point!.y,
		maxY: end.point!.y,
	};
/** The box of the shape an end belongs to, or the end itself. */
export const sizeOf = (end: VisioWalkEnd): VisioRouteBox => end.of ?? bounds(end);
export const center = (end: VisioWalkEnd): VisioRoutePoint => end.shape?.center ?? end.point!;
/** The side midpoint whose normal points most nearly along (x, y), or the fixed point. */
export function walkSide(end: VisioWalkEnd, x: number, y: number): VisioRoutePoint {
	if (!end.shape) return end.point!;
	let best = end.shape.sites[0]!;
	for (const site of end.shape.sites)
		if (site.normal.x * x + site.normal.y * y > best.normal.x * x + best.normal.y * y) best = site;
	return best.point;
}

/**
 * Whether a routing style lays lines beside each other on two sides that face each other (`x`:
 * left and right, `y`: top and bottom). In the other styles a line joins the middles of the sides.
 */
export const spreadsLines = (style: number, axis: 'x' | 'y'): boolean =>
	style < 14 && ![7, 8, ...(axis === 'x' ? [4, 6, 11, 13] : [3, 5, 10, 12])].includes(style);

/** The share of its shorter side by which a shape is taken smaller to see whether it faces another. */
const FACING_INSET = 0.1;

/**
 * Whether two shapes share enough of their sides to face each other: beside (`x`) or above (`y`)
 * each other. An end on no shape is one without a size.
 */
export function visioFacing(one: VisioRouteBox, other: VisioRouteBox, axis: 'x' | 'y'): boolean {
	const inset = (box: VisioRouteBox) =>
		FACING_INSET * Math.min(box.maxX - box.minX, box.maxY - box.minY);
	const shared =
		axis === 'x'
			? Math.min(one.maxY - other.minY, other.maxY - one.minY)
			: Math.min(one.maxX - other.minX, other.maxX - one.minX);
	return shared >= inset(one) + inset(other) - 1e-6;
}

/** A line with one bend needs this much room beside the side it enters or leaves; a jog does not. */
const JOG_REACH = 0.125 - 1e-6;
/** The space the flowchart, tree and network styles need between two shapes for a jog. */
const FLOW_GAP = 0.25;
const inside = (value: number, side: { low: number; high: number }, reach = EPSILON) =>
	value >= side.low - reach && value <= side.high + reach;

/** From side to side with one turn close to the begin. */
export function visioJog(
	p: VisioRoutePoint,
	q: VisioRoutePoint,
	horizontal: boolean,
): VisioRoutePoint[] {
	const across = horizontal ? q.x - p.x : q.y - p.y;
	const turn = Math.sign(across) * Math.min(VISIO_ROUTE_CLEARANCE, Math.abs(across) * JOG);
	return horizontal
		? [p, { x: p.x + turn, y: p.y }, { x: p.x + turn, y: q.y }, q]
		: [p, { x: p.x, y: p.y + turn }, { x: q.x, y: p.y + turn }, q];
}

/**
 * The path between two ends beside each other (`sx`) or above each other (`sy`), `gap` apart, over
 * the sides that look at each other, or undefined when Visio takes other sides
 * (`connector-lanes-native.json`).
 */
export function facingPath(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	sx: number,
	sy: number,
	gap: number,
	style: number,
): VisioRoutePoint[] | undefined {
	const p = walkSide(begin, sx, sy),
		q = walkSide(end, -sx, -sy);
	const flat = sx !== 0;
	const across = (point: VisioRoutePoint) => (flat ? point.y : point.x);
	const side = (box: VisioRouteBox) =>
		flat ? { low: box.minY, high: box.maxY } : { low: box.minX, high: box.maxX };
	const a = side(sizeOf(begin)),
		b = side(sizeOf(end));
	const straight = (at: number) =>
		[p, q].map((point) => (flat ? { x: point.x, y: at } : { x: at, y: point.y }));
	const jog = () => visioJog(p, q, flat);
	const facing = visioFacing(sizeOf(begin), sizeOf(end), flat ? 'x' : 'y');
	const spreads = spreadsLines(style, flat ? 'x' : 'y');
	const flow = style > 2 && style < 14;
	// The flowchart, tree and network styles go over these sides however far the shapes are shifted.
	if (begin.shape && end.shape && !spreads)
		return facing || (flow && gap >= FLOW_GAP) ? jog() : undefined;
	const slides = [begin, end].filter((end) => end.shape?.floating).length;
	const free = [begin, end].some((end) => !end.shape && !end.of);
	if (slides === 2)
		return facing ? straight((Math.max(a.low, b.low) + Math.min(a.high, b.high)) / 2) : undefined;
	if (slides && spreads && (!free || facing)) {
		const [fixed, along] = begin.shape?.floating ? [q, a] : [p, b];
		if (inside(across(fixed), along)) return straight(across(fixed));
	}
	const at = across(center(begin)),
		goal = across(center(end));
	const way = Math.sign(goal - at);
	/** With one bend: out of (`first`) or into the side next to the other end. */
	const elbow = (first: boolean) => {
		const one = first ? walkSide(begin, flat ? 0 : way, flat ? way : 0) : p,
			two = first ? q : walkSide(end, flat ? 0 : -way, flat ? -way : 0);
		return [one, flat === first ? { x: one.x, y: two.y } : { x: two.x, y: one.y }, two];
	};
	// A connection point on another side is not left or entered this way.
	const looks = (end: VisioWalkEnd, x: number, y: number) =>
		!end.of || (end.leaves && end.leaves.x * x + end.leaves.y * y > 1 - EPSILON);
	if (!(begin.shape && end.shape) && looks(begin, sx, sy) && looks(end, -sx, -sy)) {
		if (free) {
			if (facing) return jog();
			if (inside(at, b)) return [p, flat ? { x: p.x, y: q.y } : { x: q.x, y: p.y }, q];
		} else if (begin.shape || end.shape) {
			// The other end has to be beside the glued shape, unless the style is a flow.
			const near = begin.shape ? inside(goal, a, JOG_REACH) : inside(at, b, JOG_REACH);
			if (flow ? facing || (!spreads && gap >= FLOW_GAP) : near) return jog();
			return elbow(!!begin.shape);
		}
	}
	const whole = begin.shape && end.shape;
	const from = side(bounds(end));
	if (!inside(at, from, whole && !slides ? JOG_REACH : EPSILON)) return undefined;
	// The line bends once when the end's middle is far enough past the begin shape.
	return whole && !inside(goal, a, JOG_REACH) ? elbow(true) : jog();
}

/**
 * The path of a simple routing style between whole shapes that do not look at each other: down or
 * up and half way across (17, 19), or left or right and half way up (18, 20), or one bend, level
 * first (21) or upright first (22).
 */
export function simplePath(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	sx: number,
	sy: number,
	gapX: number,
	gapY: number,
	style: number,
): VisioRoutePoint[] | undefined {
	if (!begin.shape || !end.shape || style < 17 || style > 22) return undefined;
	if (style < 21) {
		const flat = style % 2 === 0;
		if ((flat ? gapX : gapY) < -EPSILON) return undefined;
		return flat
			? visioJog(walkSide(begin, sx, 0), walkSide(end, -sx, 0), true)
			: visioJog(walkSide(begin, 0, sy), walkSide(end, 0, -sy), false);
	}
	const flat = style === 21;
	const p = flat ? walkSide(begin, sx, 0) : walkSide(begin, 0, sy),
		q = flat ? walkSide(end, 0, -sy) : walkSide(end, -sx, 0);
	const corner = flat ? { x: q.x, y: p.y } : { x: p.x, y: q.y };
	// The corner has to lie outside both shapes.
	return (corner.x - p.x) * sx + (corner.y - p.y) * sy > EPSILON &&
		(q.x - corner.x) * sx + (q.y - corner.y) * sy > EPSILON
		? [p, corner, q]
		: undefined;
}
