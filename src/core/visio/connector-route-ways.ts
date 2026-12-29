import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import {
	relevantObstacles,
	routeCrossings,
	VISIO_ROUTE_CLEARANCE as CLEARANCE,
} from './connector-route-avoid';
import { visioFacing, visioJog, walkSide, type VisioWalkEnd } from './connector-route-sides';
import { visioWalkPath, visioWalkRoute } from './connector-route-walk';

/** What a line over another side keeps from the shape it enters (LineToNode of a new page). */
const NODE_SPACE = 0.125;
const EPSILON = 1e-9;

const middle = (end: VisioWalkEnd): VisioRoutePoint => end.shape?.center ?? end.point!;

/** Out of one side, past both shapes and into the same side of the other one. */
function over(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	x: number,
	y: number,
): VisioRoutePoint[] | undefined {
	const p = walkSide(begin, x, y),
		q = walkSide(end, x, y);
	const level = (p.x * x + p.y * y + CLEARANCE) * (x + y);
	if (level * (x + y) < q.x * x + q.y * y + NODE_SPACE - EPSILON) return undefined;
	return y
		? [p, { x: p.x, y: level }, { x: q.x, y: level }, q]
		: [p, { x: level, y: p.y }, { x: level, y: q.y }, q];
}

/**
 * The other right-angle ways of a line that begins on a whole shape, in the order Visio 16 takes
 * them when the first one, `path`, is blocked or lies on another line
 * (`connector-lanes-native.json`). A line between facing sides goes over the top or the bottom (to
 * the right or the left when the shapes are above each other), where the end shape reaches no
 * further than its begin. A line with a bend swaps its two legs, then jogs from side to side, then
 * from top to bottom.
 */
export function visioWalkWays(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	path: readonly VisioRoutePoint[],
): VisioRoutePoint[][] {
	const from = middle(begin),
		to = middle(end);
	const sx = to.x >= from.x ? 1 : -1,
		sy = to.y >= from.y ? 1 : -1;
	const one = path[0]!,
		two = path[1]!;
	const flat = Math.abs(one.y - two.y) < EPSILON;
	if (path.length !== 3) {
		if (!begin.shape) return [];
		const sides = flat
			? [
					[0, sx],
					[0, -sx],
				]
			: [
					[sy, 0],
					[-sy, 0],
				];
		return sides
			.map(([x, y]) => over(begin, end, x!, y!))
			.filter((way): way is VisioRoutePoint[] => way !== undefined);
	}
	// Only the way that leaves up or down first was recorded being blocked.
	if (flat) return [];
	const p = walkSide(begin, sx, 0),
		q = walkSide(end, 0, -sy);
	// The swapped legs need the end shape to begin past the middle of the begin shape.
	const swapped = (q.y - p.y) * sy > EPSILON ? [[p, { x: q.x, y: p.y }, q]] : [];
	if (!begin.shape) return swapped;
	return [
		...swapped,
		visioJog(p, walkSide(end, -sx, 0), true),
		visioJog(walkSide(begin, 0, sy), q, false),
	];
}

/**
 * The straight line of the page styles that draw one, for a connector without a style of its own:
 * middle to middle (16), between the tops and bottoms (7 and 14, the vertical tree and chart styles)
 * or the left and right sides (8 and 15), the other pair when only those are apart, or between the
 * near corners (2; the sides when the shapes are level or above each other). Undefined for the other styles, and where none of these has room for its line.
 */
export function visioStraightWay(
	style: number,
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
): VisioRoutePoint[] | undefined {
	if (![2, 7, 8, 14, 15, 16].includes(style)) return undefined;
	if (style === 16 || (begin.point && end.point)) return visioWalkRoute(begin, end, 'straight');
	const from = middle(begin),
		to = middle(end);
	const sx = to.x >= from.x ? 1 : -1,
		sy = to.y >= from.y ? 1 : -1;
	const a = begin.shape?.bounds ?? { minX: from.x, maxX: from.x, minY: from.y, maxY: from.y },
		b = end.shape?.bounds ?? { minX: to.x, maxX: to.x, minY: to.y, maxY: to.y };
	const apartX = Math.max(b.minX - a.maxX, a.minX - b.maxX) > 0,
		apartY = Math.max(b.minY - a.maxY, a.minY - b.maxY) > 0;
	if (style === 2 && apartX && apartY) {
		return [
			{ x: sx > 0 ? a.maxX : a.minX, y: sy > 0 ? a.maxY : a.minY },
			{ x: sx > 0 ? b.minX : b.maxX, y: sy > 0 ? b.minY : b.maxY },
		];
	}
	// Shapes with no room for the sides of the style take the others when they face each other.
	let upright = style === 7 || style === 14;
	// Sides without connection points have a level or upright line of their own (`facingPath`).
	if (style === 2 && [begin, end].some((end) => !end.shape || end.shape.floating)) return undefined;
	if (!(upright ? apartY : apartX)) {
		upright = !upright;
		if (!(upright ? apartY : apartX) || !visioFacing(a, b, upright ? 'y' : 'x')) return undefined;
	}
	return upright
		? [walkSide(begin, 0, sy), walkSide(end, 0, -sy)]
		: [walkSide(begin, sx, 0), walkSide(end, -sx, 0)];
}

interface Block {
	/** Along the line, from its begin. */
	from: number;
	to: number;
	/** Across it; high is the side Visio prefers: above, or left of an upright line. */
	low: number;
	high: number;
}

/**
 * The way of a level or upright line past the shapes on it. It turns shortly before a shape and
 * passes its nearer side. When the next shape is in the way there too, and its own nearer side
 * clears both, the line takes that one at once; otherwise it changes over just before the next
 * shape. It stays on its side up to the far end. A shape right in the middle is passed on the
 * preferred side, or on the other one if only that is free; the line then comes back before its end.
 */
export function visioPassShapes(
	begin: VisioRoutePoint,
	end: VisioRoutePoint,
	obstacles: readonly VisioRouteBox[],
): VisioRoutePoint[] | undefined {
	const upright = Math.abs(begin.x - end.x) < EPSILON;
	if (!upright && Math.abs(begin.y - end.y) >= EPSILON) return undefined;
	const along = upright ? 'y' : 'x';
	const way = Math.sign(end[along] - begin[along]);
	const length = Math.abs(end[along] - begin[along]);
	if (!way) return undefined;
	const near = relevantObstacles(begin, end, obstacles);
	const blocks: Block[] = near
		.map((box) => {
			const ends = (upright ? [box.minY, box.maxY] : [box.minX, box.maxX]).map(
				(at) => (at - begin[along]) * way,
			);
			const sides = upright
				? [begin.x - box.maxX, begin.x - box.minX]
				: [box.minY - begin.y, box.maxY - begin.y];
			return {
				from: Math.min(...ends),
				to: Math.max(...ends),
				low: sides[0]!,
				high: sides[1]!,
			};
		})
		.filter((block) => block.to > 0 && block.from < length)
		.sort((a, b) => a.from - b.from);
	const hit = (level: number, from: number, to = length) =>
		blocks.find(
			(block) =>
				block.to > from + EPSILON &&
				block.from < to - EPSILON &&
				level > block.low + EPSILON &&
				level < block.high - EPSILON,
		);
	const nearer = (block: Block) => {
		const low = block.low - CLEARANCE,
			high = block.high + CLEARANCE;
		return Math.abs(high) <= Math.abs(low) + EPSILON ? high : low;
	};
	const turns: { at: number; level: number }[] = [];
	let at = 0,
		level = 0,
		back = false;
	for (let count = 0; count <= blocks.length; count++) {
		const block = hit(level, at);
		if (!block) break;
		const turn = block.from - CLEARANCE;
		if (turn <= at + EPSILON) return undefined;
		let next = nearer(block);
		const low = block.low - CLEARANCE;
		if (Math.abs(next + low) < EPSILON && hit(next, turn) && !hit(low, turn)) {
			next = low;
			back = true;
		}
		for (const _ of blocks) {
			const later = hit(next, turn);
			if (!later) break;
			const both = nearer(later);
			if (hit(both, turn, later.to)) break;
			next = both;
		}
		if (Math.abs(next) < CLEARANCE && !hit(0, turn)) next = 0;
		turns.push({ at: turn, level: next });
		at = turn;
		level = next;
	}
	if (!turns.length || hit(level, at)) return undefined;
	const page = (place: number, across: number): VisioRoutePoint =>
		upright
			? { x: begin.x - across, y: begin.y + way * place }
			: { x: begin.x + way * place, y: begin.y + across };
	const path = [begin];
	let before = 0;
	for (const turn of turns) {
		path.push(page(turn.at, before), page(turn.at, turn.level));
		before = turn.level;
	}
	if (level) {
		const last = back ? length - CLEARANCE : length;
		path.push(page(last, level));
		if (back) path.push(page(last, 0));
	}
	path.push(end);
	return routeCrossings(path, near) ? undefined : path;
}

/** The ways of a line with one bend between two free points round a shape on one of its legs. */
function cornerWays(
	begin: VisioRoutePoint,
	end: VisioRoutePoint,
	obstacles: readonly VisioRouteBox[],
): VisioRoutePoint[][] {
	const sx = Math.sign(end.x - begin.x),
		sy = Math.sign(end.y - begin.y);
	const near = relevantObstacles(begin, end, obstacles);
	// Seen with the first leg along `u`; `flip` turns the sheet for the way that starts sideways.
	const detour = (flip: boolean, second: boolean): VisioRoutePoint[] | undefined => {
		const at = (u: number, v: number) => (flip ? { x: u, y: v } : { x: v, y: u });
		const [u0, v0, u1, v1, su, sv] = flip
			? [begin.x, begin.y, end.x, end.y, sx, sy]
			: [begin.y, begin.x, end.y, end.x, sy, sx];
		const [one, two] = second ? [at(u1, v0), at(u1, v1)] : [at(u0, v0), at(u1, v0)];
		let turn: number | undefined, beside: number | undefined;
		for (const box of near) {
			if (!routeCrossings([one, two], [box])) continue;
			const [minU, maxU, minV, maxV] = flip
				? [box.minX, box.maxX, box.minY, box.maxY]
				: [box.minY, box.maxY, box.minX, box.maxX];
			const before = su > 0 ? minU - CLEARANCE : maxU + CLEARANCE;
			if (turn !== undefined && (before - turn) * su >= 0) continue;
			turn = before;
			beside = sv > 0 ? maxV + CLEARANCE : minV - CLEARANCE;
		}
		if (turn === undefined || (turn - u0) * su <= 0) return undefined;
		const lane = second ? v1 - sv * CLEARANCE : beside!;
		if ((lane - v0) * sv <= 0 || (v1 - lane) * sv < 0) return undefined;
		return [begin, at(turn, v0), at(turn, lane), at(u1, lane), end];
	};
	return [
		detour(false, false),
		detour(true, false),
		detour(false, true),
		detour(true, true),
	].filter((path): path is VisioRoutePoint[] => path !== undefined);
}

/**
 * The right-angle way of Visio between two ends when shapes are on its first one, or undefined for
 * a drawing that was not recorded (the caller's router then finds a way).
 */
export function visioWayAround(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	obstacles: readonly VisioRouteBox[],
	/** The routing style in effect. */
	style = 0,
): VisioRoutePoint[] | undefined {
	const path = visioWalkPath(begin, end, style);
	if (!path) return undefined;
	const clear = (way: readonly VisioRoutePoint[]) => !routeCrossings(way, obstacles);
	if (clear(path)) return path;
	const way = visioWalkWays(begin, end, path).find(clear);
	if (way) return way;
	if (path.length === 3)
		return begin.point && end.point
			? cornerWays(begin.point, end.point, obstacles).find(clear)
			: undefined;
	if (path.length !== 2) return undefined;
	const [from, to] = [path[0]!, path[1]!];
	if (!end.shape) return begin.shape ? undefined : visioPassShapes(from, to, obstacles);
	// The line enters the end shape from the side it passed the others on.
	const flat = Math.abs(from.y - to.y) < EPSILON;
	const centre = end.shape.center;
	const pass = visioPassShapes(
		from,
		flat ? { x: centre.x, y: from.y } : { x: from.x, y: centre.y },
		obstacles,
	);
	const last = pass?.at(-2);
	if (!pass || !last) return undefined;
	const x = flat ? 0 : Math.sign(last.x - from.x),
		y = flat ? Math.sign(last.y - from.y) : 0;
	const enter = walkSide(end, x, y);
	if ((last.x - enter.x) * x + (last.y - enter.y) * y < NODE_SPACE) return undefined;
	const result = [
		...pass.slice(0, -2),
		flat ? { x: enter.x, y: last.y } : { x: last.x, y: enter.y },
		enter,
	];
	return clear(result) ? result : undefined;
}
