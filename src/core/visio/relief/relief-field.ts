import type { Point2 } from '../solid-3d';
import type { ReliefEdge } from './relief-outline';

/** Places of a field that are not on a bevel: beside the area, and on its flat face. */
export const OUTSIDE = -1;
export const FACE = 1e9;

/** What a bevel runs around. */
export interface ReliefArea {
	edges: readonly ReliefEdge[];
	/** The outlines to fill, one after the other (each even-odd). */
	fills: readonly (readonly Pick<ReliefEdge, 'from' | 'to'>[])[];
	/** How far inwards bevels reach at most: to the middle of a line. */
	reach: number;
}

/** A grid over the plane of a shape: which part of which bevel lies at each place. */
export interface ReliefField {
	columns: number;
	rows: number;
	/** The lower left corner, and how many places a unit has. */
	x: number;
	y: number;
	scale: number;
	/** How far inside the outer edge a place is, `OUTSIDE` or `FACE`. */
	depth: Float32Array;
	/** The direction into the area, of the edge whose bevel it is. */
	intoX: Float32Array;
	intoY: Float32Array;
}
export interface Box {
	x: number;
	y: number;
	width: number;
	height: number;
}
/** What the reliefs of a page may still cost: places of the grids, and visits to them. */
export interface ReliefBudget {
	places: number;
	/** The most places for all grids of one solid. Bevels are coarser on a page with many of them. */
	each: number;
	visits: number;
}

/** The bevel of one edge, a band that ends on the mitres of its corners or where these meet. */
export interface Band {
	edge: ReliefEdge;
	/** The direction of the edge. */
	along: Point2;
	/** Its length at the outer edge, and what that gains for each unit inwards. */
	length: number;
	growth: number;
	/** How far inwards it reaches. */
	end: number;
	/** The place of its start at a depth of `t`, and of its end. */
	start(t: number): Point2;
	stop(t: number): Point2;
}
/** The bands of a bevel that starts `before` units outside the edges and is `reach` wide. */
export function reliefBands(edges: readonly ReliefEdge[], before: number, reach: number): Band[] {
	return edges.flatMap((edge) => {
		const { from, to, fromMitre, toMitre } = edge;
		const long = Math.hypot(to.x - from.x, to.y - from.y);
		const along = { x: (to.x - from.x) / long, y: (to.y - from.y) / long };
		const growth = (toMitre.x - fromMitre.x) * along.x + (toMitre.y - fromMitre.y) * along.y;
		const length = long - before * growth;
		if (!(length > 0)) return [];
		const end = growth < 0 ? Math.min(reach, -length / growth) : reach;
		const at = (p: Point2, m: Point2) => (t: number) => ({
			x: p.x + (t - before) * m.x,
			y: p.y + (t - before) * m.y,
		});
		return [
			{ edge, along, length, growth, end, start: at(from, fromMitre), stop: at(to, toMitre) },
		];
	});
}
/** The direction of the surface at a share of the way along an edge. */
export function facingAt(edge: ReliefEdge, share: number, out: [number, number]): void {
	const { fromFacing: a, toFacing: b } = edge;
	const s = Math.max(0, Math.min(1, share));
	const [x, y] = [a.x + (b.x - a.x) * s, a.y + (b.y - a.y) * s];
	const long = Math.sqrt(x * x + y * y) || 1;
	out[0] = x / long;
	out[1] = y / long;
}

/** Marks the places inside the edges, row by row (even-odd). */
function fillFaces(field: ReliefField, edges: ReliefArea['fills'][number]): void {
	const crossings = new Map<number, number[]>();
	for (const { from, to } of edges) {
		const [a, b] = from.y < to.y ? [from, to] : [to, from];
		const first = Math.max(0, Math.ceil((a.y - field.y) * field.scale - 0.5));
		const last = Math.min(field.rows - 1, Math.ceil((b.y - field.y) * field.scale - 0.5) - 1);
		const slope = (b.x - a.x) / (b.y - a.y);
		for (let row = first; row <= last; row++) {
			const y = field.y + (row + 0.5) / field.scale;
			const x = (a.x + (y - a.y) * slope - field.x) * field.scale;
			const xs = crossings.get(row);
			if (xs) xs.push(x);
			else crossings.set(row, [x]);
		}
	}
	for (const [row, xs] of crossings) {
		xs.sort((a, b) => a - b);
		for (let i = 0; i + 1 < xs.length; i += 2) {
			const first = Math.max(0, Math.ceil(xs[i]! - 0.5));
			const last = Math.min(field.columns, Math.ceil(xs[i + 1]! - 0.5));
			if (last > first)
				field.depth.fill(FACE, row * field.columns + first, row * field.columns + last);
		}
	}
}
/**
 * The field of a shape's bevels over `box`. Where the bevels of two edges meet, the nearer edge has
 * the place. Undefined when that costs more than is left.
 */
export function reliefField(
	area: ReliefArea,
	bands: readonly Band[],
	before: number,
	box: Box,
	scale: number,
	budget: ReliefBudget,
): ReliefField | undefined {
	const columns = Math.max(1, Math.ceil(box.width * scale));
	const rows = Math.max(1, Math.ceil(box.height * scale));
	const places = columns * rows;
	const visits = bands.reduce(
		(sum, { length, growth, end }) =>
			sum + 8 + (Math.max(length, length + growth * end) * scale + 2) * (end * scale + 2),
		area.fills.reduce(
			(sum, edges) =>
				sum + edges.reduce((all, { from, to }) => all + 4 + Math.abs(to.y - from.y) * scale, 0),
			0,
		),
	);
	if (!(places <= budget.places && visits <= budget.visits)) return undefined;
	budget.places -= places;
	budget.visits -= visits;
	const field: ReliefField = {
		columns,
		rows,
		x: box.x,
		y: box.y,
		scale,
		depth: new Float32Array(places).fill(OUTSIDE),
		intoX: new Float32Array(places),
		intoY: new Float32Array(places),
	};
	for (const edges of area.fills) fillFaces(field, edges);
	const facing: [number, number] = [0, 0];
	for (const { edge, along, length, growth, end, start, stop } of bands) {
		// Where the start of the edge is along it, at the edge itself and for each unit inwards.
		const origin = edge.from.x * along.x + edge.from.y * along.y;
		const shift = edge.fromMitre.x * along.x + edge.fromMitre.y * along.y;
		const corners = [start(0), stop(0), stop(end), start(end)];
		const ys = corners.map((p) => (p.y - field.y) * scale);
		const last = Math.min(rows - 1, Math.ceil(Math.max(...ys) - 0.5));
		for (let row = Math.max(0, Math.floor(Math.min(...ys) - 0.5)); row <= last; row++) {
			const y = field.y + (row + 0.5) / scale;
			let [left, right] = [Infinity, -Infinity];
			for (const [i, a] of corners.entries()) {
				const b = corners[(i + 1) % 4]!;
				if (a.y > y === b.y > y) continue;
				const x = a.x + ((y - a.y) / (b.y - a.y)) * (b.x - a.x);
				if (x < left) left = x;
				if (x > right) right = x;
			}
			const first = Math.max(0, Math.ceil((left - field.x) * scale - 0.51));
			const stopAt = Math.min(columns - 1, Math.floor((right - field.x) * scale - 0.49));
			for (let column = first; column <= stopAt; column++) {
				const x = field.x + (column + 0.5) / scale;
				const t = before + (x - edge.from.x) * edge.x + (y - edge.from.y) * edge.y;
				const at = row * columns + column;
				const now = field.depth[at]!;
				if (t < 0 || t > end || (now !== OUTSIDE && now <= t)) continue;
				const at0 = x * along.x + y * along.y - origin - (t - before) * shift;
				facingAt(edge, at0 / (length + growth * t || 1), facing);
				field.depth[at] = t;
				field.intoX[at] = facing[0];
				field.intoY[at] = facing[1];
			}
		}
	}
	return field;
}
