import { pieceCrossings, rayCrossings, selfCrossings } from './curve-crossings';
import {
	boxOfLoop,
	joinArcs,
	outlineArea,
	rayMayMeet,
	sameCurve,
	type CurveLoop,
} from './curve-loops';
import {
	boxesMeet,
	boxOf,
	CURVE_TOLERANCE,
	distanceBetween,
	partOf,
	pointOn,
	type CurveBox,
	type CurvePiece,
} from './curve-piece';
import { backwards, toPiece, walkEdges, type Edge, type Half } from './curve-walk';
import type { Point2 } from './svg-path-types';

/** One outline of a shape. `fill` says that it bounds an area; an open one never does. */
export interface CurveContour {
	readonly pieces: readonly CurvePiece[];
	readonly fill: boolean;
}
/** The outlines of one shape; its filled ones bound its area together, by the even-odd rule. */
export type CurveShape = readonly CurveContour[];

export class CurveLimitError extends Error {}

/** Two parts between the same points whose middles are nearer than this are one part. */
const SAME = CURVE_TOLERANCE * 4;

interface Cut {
	piece: CurvePiece;
	start: number;
	end: number;
}

/**
 * The outlines of some shapes, cut wherever they cross or touch each other or themselves. `spend` is
 * called for every unit of work, and stops it by throwing.
 */
export class CurveArrangement {
	private readonly nodes: Point2[] = [];
	private readonly cells = new Map<string, number[]>();
	/** Per shape and contour, the parts in the order they are drawn. */
	private readonly cuts: { shape: number; contour: CurveContour; parts: Cut[] }[] = [];
	private readonly boxes: { piece: CurvePiece; box: CurveBox; shape: number }[] = [];

	constructor(
		private readonly shapes: readonly CurveShape[],
		private readonly spend: () => void,
		maxPieces: number,
	) {
		const flat = shapes.flatMap((shape, index) =>
			shape.flatMap((contour) => contour.pieces.map((piece) => ({ piece, contour, shape: index }))),
		);
		if (flat.length > maxPieces) throw new CurveLimitError('Too many outline segments.');
		const items = flat.map((item) => ({ ...item, box: boxOf(item.piece), at: [0, 1] }));
		let crossings = 0;
		// Swept from left to right, so that only pieces that share a stretch of x are compared.
		const order = [...items].sort((a, b) => a.box.minX - b.box.minX);
		for (let i = 0; i < order.length; i++) {
			const a = order[i]!;
			a.at.push(...selfCrossings(a.piece, spend));
			for (let j = i + 1; j < order.length; j++) {
				const b = order[j]!;
				if (b.box.minX > a.box.maxX + CURVE_TOLERANCE) break;
				spend();
				if (!boxesMeet(a.box, b.box, CURVE_TOLERANCE)) continue;
				for (const [s, t] of pieceCrossings(a.piece, b.piece, spend)) {
					a.at.push(s);
					b.at.push(t);
					if ((crossings += 1) > maxPieces * 8)
						throw new CurveLimitError('The outlines cross too often.');
				}
			}
		}
		for (const item of items) {
			if (item.contour.fill)
				this.boxes.push({ piece: item.piece, box: item.box, shape: item.shape });
			let last = this.cuts.at(-1);
			if (last?.contour !== item.contour || last.shape !== item.shape)
				this.cuts.push((last = { shape: item.shape, contour: item.contour, parts: [] }));
			const at = item.at.sort((a, b) => a - b);
			let from = 0,
				start = this.node(pointOn(item.piece, 0));
			for (const to of at) {
				if (!(to > from)) continue;
				const end = this.node(pointOn(item.piece, to));
				const piece = partOf(item.piece, from, to);
				// What is too short to have two ends is left out, but not an outline back to its start.
				if (end === start && distanceBetween(pointOn(piece, 0.5), this.nodes[end]!) < 1e-5)
					continue;
				last.parts.push({ piece, start, end });
				from = to;
				start = end;
			}
		}
	}

	/** The point's number; points nearer than the tolerance share one. */
	private node(p: Point2): number {
		const size = CURVE_TOLERANCE * 4;
		const x = Math.round(p.x / size),
			y = Math.round(p.y / size);
		for (let i = -1; i <= 1; i++)
			for (let j = -1; j <= 1; j++)
				for (const index of this.cells.get(`${x + i},${y + j}`) ?? [])
					if (distanceBetween(this.nodes[index]!, p) <= CURVE_TOLERANCE * 3) return index;
		const index = this.nodes.push(p) - 1;
		const key = `${x},${y}`;
		const cell = this.cells.get(key);
		if (cell) cell.push(index);
		else this.cells.set(key, [index]);
		return index;
	}

	/** The parts, each once however many outlines run along it. */
	private edges(): Edge[] {
		const found = new Map<string, Edge[]>();
		const result: Edge[] = [];
		for (const { shape, contour, parts } of this.cuts) {
			for (const part of parts) {
				const key = `${Math.min(part.start, part.end)},${Math.max(part.start, part.end)}`;
				const middle = pointOn(part.piece, 0.5);
				let known = found.get(key);
				if (!known) found.set(key, (known = []));
				let edge = known.find((item) => {
					this.spend();
					return distanceBetween(pointOn(item.piece, 0.5), middle) < SAME;
				});
				if (!edge) {
					edge = { ...part, owners: new Map() };
					known.push(edge);
					result.push(edge);
				}
				if (contour.fill) edge.owners.set(shape, (edge.owners.get(shape) ?? 0) + 1);
			}
		}
		return result;
	}

	/** Whether each shape covers the area just left and just right of the middle of an edge. */
	private sides(edge: Edge): [left: boolean[], right: boolean[]] {
		const middle = pointOn(edge.piece, 0.5);
		const a = pointOn(edge.piece, 0.499),
			b = pointOn(edge.piece, 0.501);
		const length = distanceBetween(a, b);
		const normal = { x: -(b.y - a.y) / length, y: (b.x - a.x) / length };
		const turned = Math.atan2(normal.y, normal.x);
		for (let attempt = 0; attempt < 24; attempt++) {
			// Rays at odd angles to the left, until one misses every corner.
			const angle = turned + (((attempt * 0.618033988749895 + 0.13) % 1) - 0.5) * 2;
			const along = { x: Math.cos(angle), y: Math.sin(angle) };
			const inside = this.shapes.map(() => false);
			let clear = true;
			for (const { piece, box, shape } of this.boxes) {
				this.spend();
				if (!rayMayMeet(box, middle, along)) continue;
				// The ray leaves at most one radian off the normal, so that it is clear of its own part.
				const hits = rayCrossings(piece, middle, along, SAME * 2);
				if (!hits) {
					clear = false;
					break;
				}
				if (hits.length % 2) inside[shape] = !inside[shape];
			}
			if (!clear) continue;
			return [
				inside,
				inside.map((value, shape) => value !== ((edge.owners.get(shape) ?? 0) % 2 === 1)),
			];
		}
		throw new CurveLimitError('The outlines lie too close to each other.');
	}

	/** The outlines of the area for which `covered` holds, with the area to the left of each. */
	area(covered: (inside: readonly boolean[]) => boolean): CurveLoop[] {
		const kept: Edge[] = [];
		for (const edge of this.edges()) {
			const [left, right] = this.sides(edge);
			const inside = covered(left);
			if (inside === covered(right)) continue;
			kept.push(inside ? edge : backwards(edge));
		}
		// An area is closed: as many of its edges end at a point as start there. Outlines too near each
		// other to be told apart may fail that, and a wrong area is worse than none.
		const balance = new Map<number, number>();
		for (const { start, end } of kept) {
			balance.set(start, (balance.get(start) ?? 0) + 1);
			balance.set(end, (balance.get(end) ?? 0) - 1);
		}
		if ([...balance.values()].some((count) => count !== 0))
			throw new CurveLimitError('The outlines lie too close to each other.');
		return walkEdges(
			kept.map((edge) => ({ edge })),
			this.nodes,
			this.spend,
		).map((loop) => joinArcs(loop.map(toPiece)));
	}

	/** Every area the outlines close in, each with the outlines of its holes. */
	faces(): CurveLoop[][] {
		let edges = this.edges();
		for (;;) {
			const degree = new Map<number, number>();
			for (const { start, end } of edges)
				for (const node of [start, end]) degree.set(node, (degree.get(node) ?? 0) + 1);
			const ends = [...degree].filter(([, count]) => count === 1).map(([node]) => node);
			if (!ends.length) break;
			// Take away the loose ends, one line of edges after another.
			const at = new Map<number, Set<Edge>>();
			for (const edge of edges)
				for (const node of [edge.start, edge.end]) {
					let list = at.get(node);
					if (!list) at.set(node, (list = new Set()));
					list.add(edge);
				}
			const gone = new Set<Edge>();
			while (ends.length) {
				this.spend();
				const node = ends.pop()!;
				const list = at.get(node)!;
				if (list.size !== 1) continue;
				const [edge] = list;
				gone.add(edge!);
				list.clear();
				const other = edge!.start === node ? edge!.end : edge!.start;
				at.get(other)!.delete(edge!);
				if (at.get(other)!.size === 1) ends.push(other);
			}
			edges = edges.filter((edge) => !gone.has(edge));
		}
		const walk = () =>
			walkEdges(
				edges.flatMap((edge) => [{ edge }, { edge: backwards(edge), of: edge }]),
				this.nodes,
				this.spend,
			);
		let loops = walk();
		// An edge with the same area on both sides only links two outlines.
		const links = new Set<Edge>();
		for (const loop of loops) {
			const seen = new Set<Edge>();
			for (const { edge, of } of loop) {
				const own = of ?? edge;
				if (seen.has(own)) links.add(own);
				seen.add(own);
			}
		}
		if (links.size) {
			edges = edges.filter((edge) => !links.has(edge));
			loops = walk();
		}
		const outer: { loop: Half[]; area: number; holes: Half[][]; box: CurveBox }[] = [],
			inner: Half[][] = [];
		for (const loop of loops) {
			const area = outlineArea(loop.map(toPiece));
			if (area > 1e-12) outer.push({ loop, area, holes: [], box: boxOfLoop(loop.map(toPiece)) });
			else if (area < -1e-12) inner.push(loop);
		}
		outer.sort((a, b) => a.area - b.area);
		const parts = this.components(edges);
		for (const hole of inner) {
			const node = hole[0]!.edge.start;
			const point = this.nodes[node]!;
			const around = outer.find(({ loop, box }) => {
				this.spend();
				return (
					parts.get(loop[0]!.edge.start) !== parts.get(node) &&
					point.x > box.minX &&
					point.x < box.maxX &&
					point.y > box.minY &&
					point.y < box.maxY &&
					this.encloses(loop, point)
				);
			});
			around?.holes.push(hole);
		}
		return outer.map(({ loop, holes }) =>
			[loop, ...holes].map((part) => joinArcs(part.map(toPiece))),
		);
	}

	/** Every outline cut where it meets another or itself; what meets nothing stays whole and closed. */
	strands(): { pieces: CurveLoop; closed: boolean }[] {
		const uses = new Map<number, number>();
		for (const { parts } of this.cuts)
			for (const { start, end } of parts)
				for (const node of [start, end]) uses.set(node, (uses.get(node) ?? 0) + 1);
		const result: { pieces: CurveLoop; closed: boolean }[] = [];
		for (const { parts } of this.cuts) {
			const first = parts[0],
				last = parts.at(-1);
			if (!first || !last) continue;
			const runs: Cut[][] = [[]];
			for (const part of parts) {
				runs.at(-1)!.push(part);
				if (part !== last && uses.get(part.end)! > 2) runs.push([]);
			}
			const closed = first.start === last.end;
			const joined =
				closed &&
				runs.length > 1 &&
				uses.get(first.start) === 2 &&
				sameCurve(last.piece, first.piece);
			// Only the seam of an ellipse, which has no start of its own, is no place to cut.
			if (joined) runs[0] = [...runs.pop()!, ...runs[0]!];
			for (const run of runs)
				result.push({
					pieces: joinArcs(run.map((part) => part.piece)),
					closed: closed && runs.length === 1,
				});
		}
		return result;
	}

	private components(edges: readonly Edge[]): Map<number, number> {
		const next = new Map<number, number[]>();
		for (const { start, end } of edges) {
			for (const [from, to] of [
				[start, end],
				[end, start],
			] as const) {
				const list = next.get(from);
				if (list) list.push(to);
				else next.set(from, [to]);
			}
		}
		const result = new Map<number, number>();
		for (const seed of next.keys()) {
			if (result.has(seed)) continue;
			const pending = [seed];
			result.set(seed, seed);
			while (pending.length)
				for (const node of next.get(pending.pop()!)!)
					if (!result.has(node)) {
						result.set(node, seed);
						pending.push(node);
					}
		}
		return result;
	}

	private encloses(loop: readonly Half[], point: Point2): boolean {
		for (let attempt = 0; attempt < 24; attempt++) {
			const angle = attempt * 2.399963229728653 + 0.37;
			const along = { x: Math.cos(angle), y: Math.sin(angle) };
			let inside = false,
				clear = true;
			for (const { edge } of loop) {
				this.spend();
				const hits = rayCrossings(edge.piece, point, along, 0);
				if (!hits) {
					clear = false;
					break;
				}
				if (hits.length % 2) inside = !inside;
			}
			if (clear) return inside;
		}
		throw new CurveLimitError('The outlines lie too close to each other.');
	}
}
