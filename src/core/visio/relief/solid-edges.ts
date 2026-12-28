import { polygonData, type Point2, type Projection } from '../solid-3d';
import type { Band } from './relief-field';

/** A side of a solid with its three outer edges, where a contour and a wire frame run. */
export interface SideEdges {
	band: Band;
	/** Along the front and along the back, and from one to the other at its start and its end. */
	front: string;
	back: string;
	start?: string;
	stop?: string;
	/** Joints of a curve that a wire frame shows in black. */
	smooth: string[];
	/** The back edges of the sides beside it on a curve, half of which it hides. */
	beside: string[];
	/** How large the edges are drawn: more than 1 is nearer. */
	scale: number;
}
/** Sides that meet at less than this are one round side. */
const SMOOTH = Math.cos((16 * Math.PI) / 180);

/**
 * The edges of the sides behind `bands`, between the heights `low` and `end`. A line from front to back
 * is an edge where two sides meet at an angle, and where a round side turns away from the viewer.
 */
export function sideEdges(
	bands: readonly Band[],
	low: number,
	end: number,
	projection: Projection | undefined,
	isSeen: (band: Band) => boolean,
): SideEdges[] {
	const at = (p: Point2, z: number): Point2 => projection?.point(p.x, p.y, z) ?? p;
	const line = (p: Point2, pz: number, q: Point2, qz: number) =>
		polygonData([at(p, pz), at(q, qz)], false);
	const key = ({ x, y }: Point2) => `${Math.round(x * 1e6)} ${Math.round(y * 1e6)}`;
	const [starts, stops] = [new Map<string, Band>(), new Map<string, Band>()];
	for (const band of bands) {
		starts.set(key(band.start(0)), band);
		stops.set(key(band.stop(0)), band);
	}
	const isEdge = (a: Band, b: Band | undefined) =>
		!b || a.edge.x * b.edge.x + a.edge.y * b.edge.y < SMOOTH || isSeen(a) !== isSeen(b);
	return bands.map((band) => {
		const [p, q] = [band.start(0), band.stop(0)];
		const [first, last] = [line(p, low, p, end), line(q, low, q, end)];
		const [previous, next] = [stops.get(key(p)), starts.get(key(q))];
		const [starting, stopping] = [isEdge(band, previous), isEdge(band, next)];
		const backOf = (other: Band) => line(other.start(0), end, other.stop(0), end);
		const middle = [(p.x + q.x) / 2, (p.y + q.y) / 2, (low + end) / 2] as const;
		return {
			band,
			front: line(p, low, q, low),
			back: line(p, end, q, end),
			...(starting && { start: first }),
			...(stopping && { stop: last }),
			smooth: starting ? [] : [first],
			beside: [...(starting ? [] : [backOf(previous!)]), ...(stopping ? [] : [backOf(next!)])],
			scale: projection ? Math.round(projection.scale(...middle) * 50) / 50 : 1,
		};
	});
}
