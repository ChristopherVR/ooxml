import type { Point2 } from './solid-3d';

/** A straight piece of an outline with the direction that leads out of the area, one unit long. */
export interface Wall {
	from: Point2;
	to: Point2;
	x: number;
	y: number;
}
/**
 * Every edge is compared with every other one up to here, and they may cut each other into four times
 * as many pieces; past either, each outline counts as solid.
 */
const MAX_COMPARED = 1000;
const MAX_PIECES = 4 * MAX_COMPARED;
/** How many pairs of edges a page may still compare; without any left, each outline counts as solid. */
export interface WallBudget {
	pairs: number;
	/** Set once some outlines were not compared, so that a hole among them has no inner walls. */
	short?: boolean;
}
/** How far from an edge its two sides are looked at, as a share of its length. */
const BESIDE = 1e-4;

const areaOf = (points: readonly Point2[]) =>
	points.reduce((sum, p, i) => {
		const q = points[(i + 1) % points.length]!;
		return sum + (p.x * q.y - q.x * p.y) / 2;
	}, 0);

/** The edges of an outline, facing out of it. */
function edgesOf(points: readonly Point2[]): Wall[] {
	const turn = areaOf(points) >= 0 ? 1 : -1;
	return points.flatMap((from, i) => {
		const to = points[(i + 1) % points.length]!;
		const length = Math.hypot(to.x - from.x, to.y - from.y);
		if (length < 1e-9) return [];
		return [
			{ from, to, x: (turn * (to.y - from.y)) / length, y: (turn * (from.x - to.x)) / length },
		];
	});
}

/** Where other edges cross this one, as shares of its length, between its two ends. */
function crossings({ from, to }: Wall, edges: readonly Wall[]): number[] {
	const [dx, dy] = [to.x - from.x, to.y - from.y];
	const at = [0, 1];
	for (const { from: a, to: b } of edges) {
		const [ex, ey] = [b.x - a.x, b.y - a.y];
		const turn = dx * ey - dy * ex;
		if (Math.abs(turn) < 1e-12) continue;
		const own = ((a.x - from.x) * ey - (a.y - from.y) * ex) / turn;
		const other = ((a.x - from.x) * dy - (a.y - from.y) * dx) / turn;
		if (own > 1e-6 && own < 1 - 1e-6 && other >= 0 && other <= 1) at.push(own);
	}
	return at.sort((a, b) => a - b);
}

/** Whether a point is in the area that the edges enclose with the even-odd rule. */
function encloses(edges: readonly Wall[], x: number, y: number): boolean {
	let inside = false;
	for (const { from: a, to: b } of edges)
		if (a.y > y !== b.y > y && a.x + ((y - a.y) / (b.y - a.y)) * (b.x - a.x) > x) inside = !inside;
	return inside;
}

/**
 * The walls around the area that closed outlines enclose together with the even-odd rule. Those of a
 * hole face into it, and outlines that cross each other or themselves change sides where they do.
 */
export function wallsAround(
	outlines: readonly (readonly Point2[])[],
	budget: WallBudget = { pairs: Infinity },
): Wall[] {
	const edges = outlines.flatMap(edgesOf);
	const spend = (times: number) => {
		const pairs = times * edges.length;
		if (pairs > budget.pairs) return false;
		budget.pairs -= pairs;
		return true;
	};
	const cuts: number[][] = [];
	let pieces = 0;
	const uncompared = () => {
		if (outlines.length > 1 || pieces > edges.length) budget.short = true;
		return edges;
	};
	if (edges.length > MAX_COMPARED || !spend(edges.length)) return uncompared();
	// All crossings come first: a star of n points has about n * n of them, each with a look around it.
	for (const edge of edges) {
		const at = crossings(edge, edges);
		pieces += at.length - 1;
		if (pieces > MAX_PIECES) return uncompared();
		cuts.push(at);
	}
	if (!spend(2 * pieces)) return uncompared();
	return edges.flatMap((edge, index) => {
		const { from, to, x, y } = edge;
		const along = (t: number): Point2 => ({
			x: from.x + (to.x - from.x) * t,
			y: from.y + (to.y - from.y) * t,
		});
		const at = cuts[index]!;
		return at.slice(1).flatMap((end, i): Wall[] => {
			const start = at[i]!;
			if (end - start < 1e-6) return [];
			const middle = along((start + end) / 2);
			const step = BESIDE * (end - start) * Math.hypot(to.x - from.x, to.y - from.y);
			const out = encloses(edges, middle.x + x * step, middle.y + y * step);
			const back = encloses(edges, middle.x - x * step, middle.y - y * step);
			// Two edges in one place leave no wall there.
			if (out === back) return [];
			const piece = { from: along(start), to: along(end) };
			return [out ? { ...piece, x: -x, y: -y } : { ...piece, x, y }];
		});
	});
}
