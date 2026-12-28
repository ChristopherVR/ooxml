import { wallsAround, type Wall, type WallBudget } from '../extrusion-walls';
import type { Point2 } from '../solid-3d';

/** One straight edge of a filled area, with where its two ends go as the edge moves into the area. */
export interface ReliefEdge {
	from: Point2;
	to: Point2;
	/** The direction into the area, one unit long. */
	x: number;
	y: number;
	/** How far the ends go for each unit the edge moves inwards: along the mitres of the corners. */
	fromMitre: Point2;
	toMitre: Point2;
	/** The direction the surface has at each end: that of the edge, or in between on a curve. */
	fromFacing: Point2;
	toFacing: Point2;
}
/** Edges of an outline that turn by less than this are a curve: its flattened pieces do. */
const SMOOTH = Math.cos((16 * Math.PI) / 180);
/** A mitre reaches this many times as far as the edge moves at most, as at a corner of 14 degrees. */
const LONGEST_MITRE = 8;

/** The direction into the area of an edge `length` long. */
interface Side extends Point2 {
	length: number;
}
/** How the end of `edge` moves inwards where it meets `other`, and the way its surface faces there. */
export function joinEdges(edge: Side, other: Side): [mitre: Point2, facing: Point2] {
	const own = { x: edge.x, y: edge.y };
	const cos = own.x * other.x + own.y * other.y;
	const [x, y] = [own.x + other.x, own.y + other.y];
	if (cos < -0.98) return [own, own];
	let mitre = { x: x / (1 + cos), y: y / (1 + cos) };
	const long = Math.hypot(mitre.x, mitre.y);
	if (long > LONGEST_MITRE)
		mitre = { x: (mitre.x * LONGEST_MITRE) / long, y: (mitre.y * LONGEST_MITRE) / long };
	if (cos < SMOOTH) return [mitre, own];
	// A straight side that runs into a curve stays flat up to there.
	if (edge.length > 3 * other.length) return [mitre, own];
	if (other.length > 3 * edge.length) return [mitre, { x: other.x, y: other.y }];
	const half = Math.hypot(x, y);
	return [mitre, { x: x / half, y: y / half }];
}

/**
 * The edges of the area inside closed outlines (even-odd), each with its mitres. Where two edges
 * meet, the bevel of one ends and that of the other starts on the line between them, at an inner
 * corner as well as at an outer one: Visio draws both the same way.
 */
export function reliefEdges(
	outlines: readonly (readonly Point2[])[],
	budget?: WallBudget,
): ReliefEdge[] {
	const walls = wallsAround(outlines, budget);
	const size = walls.reduce(
		(most, { from }) => Math.max(most, Math.abs(from.x), Math.abs(from.y)),
		1e-9,
	);
	const key = ({ x, y }: Point2) =>
		`${Math.round((x / size) * 1e7)} ${Math.round((y / size) * 1e7)}`;
	// Every edge runs with the area on its left.
	const edges = walls.map(({ from, to, x, y }: Wall) => {
		const right = (to.x - from.x) * -y - (to.y - from.y) * -x < 0;
		const length = Math.hypot(to.x - from.x, to.y - from.y);
		return { ...(right ? { from: to, to: from } : { from, to }), x: -x, y: -y, length };
	});
	const [starts, stops] = [new Map<string, number[]>(), new Map<string, number[]>()];
	const add = (map: Map<string, number[]>, at: Point2, index: number) => {
		const list = map.get(key(at));
		if (list) list.push(index);
		else map.set(key(at), [index]);
	};
	for (const [index, edge] of edges.entries()) {
		add(starts, edge.from, index);
		add(stops, edge.to, index);
	}
	const corner = (edge: (typeof edges)[number], others: readonly number[] | undefined) =>
		// Where the outlines touch or cross, more than two edges meet: each of them ends plainly.
		joinEdges(edge, others?.length === 1 ? edges[others[0]!]! : edge);
	return edges.map((edge) => {
		const { length: _, ...rest } = edge;
		const [fromMitre, fromFacing] = corner(edge, stops.get(key(edge.from)));
		const [toMitre, toFacing] = corner(edge, starts.get(key(edge.to)));
		return { ...rest, fromMitre, toMitre, fromFacing, toFacing };
	});
}

/** The turn between two points of a round corner, less than a curve has at most (`SMOOTH`). */
const ARC = Math.PI / 14;
/**
 * The outlines moved out of the area by `by`, with round corners or with pointed ones. `edges` are
 * those of the outlines, and tell on which side the area is.
 */
export function grownOutlines(
	outlines: readonly (readonly Point2[])[],
	edges: readonly ReliefEdge[],
	by: number,
	round: boolean,
): Point2[][] {
	const key = (a: Point2, b: Point2) => `${a.x} ${a.y} ${b.x} ${b.y}`;
	const into = new Map<string, ReliefEdge>();
	for (const edge of edges) {
		into.set(key(edge.from, edge.to), edge);
		into.set(key(edge.to, edge.from), edge);
	}
	return outlines.map((points) => {
		const sides = points.map((from, i): Side => {
			const to = points[(i + 1) % points.length]!;
			const length = Math.hypot(to.x - from.x, to.y - from.y) || 1;
			// Where outlines cross, the area is on either side of an edge: any will do.
			const { x, y } = into.get(key(from, to)) ?? {
				x: (from.y - to.y) / length,
				y: (to.x - from.x) / length,
			};
			return { x: -x, y: -y, length };
		});
		return points.flatMap((p, i) => {
			const [a, b] = [sides[(i + points.length - 1) % points.length]!, sides[i]!];
			const [q, before] = [
				points[(i + 1) % points.length]!,
				points[(i + points.length - 1) % points.length]!,
			];
			const cross = a.x * b.y - a.y * b.x;
			// Whether the outline turns away from where it moves to.
			const outer = a.x * (q.x - p.x) + a.y * (q.y - p.y) < 0;
			const turn = Math.atan2(cross, a.x * b.x + a.y * b.y);
			if (!round || !outer || Math.abs(turn) < ARC || (before.x === q.x && before.y === q.y)) {
				const [{ x, y }] = joinEdges(a, b);
				return [{ x: p.x + by * x, y: p.y + by * y }];
			}
			const steps = Math.ceil(Math.abs(turn) / ARC);
			return Array.from({ length: steps + 1 }, (_, step) => {
				const angle = (turn * step) / steps;
				const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
				return {
					x: p.x + by * (a.x * cos - a.y * sin),
					y: p.y + by * (a.x * sin + a.y * cos),
				};
			});
		});
	});
}
