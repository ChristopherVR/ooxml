/**
 * Regions bounded by polygons, and what two of them share. A region may have dents, holes,
 * crossing outlines and any number of parts, filled by the non-zero or the even-odd rule.
 *
 * The plane is cut into horizontal slabs at every corner and every crossing, so inside one slab
 * the edges only stand side by side and counting them from left to right says what is inside. The
 * outline is then the sides of the inside pieces, and at each slab border what one slab covers and
 * the other does not. That closes every outline whatever the rounding of a crossing does, which
 * tracing algorithms that classify crossings do not. DOM-free.
 */

export type RegionPoint = readonly [x: number, y: number];

export interface Region {
	readonly polygons: readonly (readonly RegionPoint[])[];
	/** Filled with the even-odd rule instead of the non-zero one. */
	readonly evenOdd?: boolean | undefined;
}

/** The work a caller allows: about one unit for each edge visited. */
export interface RegionBudget {
	left: number;
}

/** Coordinates beyond this are refused: products of them would lose the drawing's precision. */
const MAX_COORDINATE = 1e7;
/** Points and corners flatter than this are rounding, not shape. */
const EPSILON = 1e-6;
/** Crossings one slab may hold; a denser tangle is refused. */
const MAX_CROSSINGS = 50_000;
/** Pieces one outline is built from at most: they are kept until it is joined. */
const MAX_PIECES = 1_000_000;

/** An edge from its upper to its lower end. */
interface Edge {
	x0: number;
	y0: number;
	x1: number;
	y1: number;
	/** 1 when the polygon runs down along it, -1 when up. */
	winding: number;
	second: boolean;
}

/** An inside piece of a slab: its left and right side at the slab's top and bottom. */
interface Span {
	left0: number;
	left1: number;
	right0: number;
	right1: number;
	/** The edge each side lies on; undefined where rounding moved the side off it. */
	leftEdge: Edge | undefined;
	rightEdge: Edge | undefined;
}

/** A side that runs on through several slabs. */
interface Run {
	left: boolean;
	x0: number;
	y0: number;
	x1: number;
	y1: number;
}

const xAt = (edge: Edge, y: number): number =>
	y <= edge.y0
		? edge.x0
		: y >= edge.y1
			? edge.x1
			: edge.x0 + ((y - edge.y0) * (edge.x1 - edge.x0)) / (edge.y1 - edge.y0);

/** The edges of a clip, kept as every shape under it is measured against the same ones. */
const clipEdges = new WeakMap<Region, ReturnType<typeof readEdges>>();

/** `readEdges`, paid for: in full the first time, then only for looking through them. */
function edgesOf(region: Region, second: boolean, budget: RegionBudget) {
	const known = second ? clipEdges.get(region) : undefined;
	const points = region.polygons.reduce((sum, polygon) => sum + polygon.length, 0);
	if ((budget.left -= known ? points >> 4 : points) < 0) return undefined;
	const read = known ?? readEdges(region, second);
	if (second && !known) clipEdges.set(region, read);
	return read;
}

/** The edges of `region`, and the rows it covers; undefined for coordinates out of range. */
function readEdges(region: Region, second: boolean) {
	const edges: Edge[] = [];
	let top = Infinity;
	let bottom = -Infinity;
	for (const polygon of region.polygons)
		for (let index = 0; index < polygon.length; index++) {
			const [ax, ay] = polygon[index]!;
			const [bx, by] = polygon[(index + 1) % polygon.length]!;
			if (!(Math.abs(ax) <= MAX_COORDINATE && Math.abs(ay) <= MAX_COORDINATE)) return undefined;
			top = Math.min(top, ay);
			bottom = Math.max(bottom, ay);
			if (ay < by) edges.push({ x0: ax, y0: ay, x1: bx, y1: by, winding: 1, second });
			else if (ay > by) edges.push({ x0: bx, y0: by, x1: ax, y1: ay, winding: -1, second });
		}
	return { edges, top, bottom };
}

/** Where edges that all pass through the slab `from`..`to` cross inside it; undefined for too many. */
function crossings(active: Edge[], from: number, to: number, budget: RegionBudget) {
	const order = active
		.map((edge) => ({ x0: xAt(edge, from), x1: xAt(edge, to) }))
		.sort((a, b) => a.x0 - b.x0 || a.x1 - b.x1);
	const found: number[] = [];
	// Each step an entry moves back past another is a pair that changes sides in the slab.
	for (let index = 1; index < order.length; index++) {
		const entry = order[index]!;
		let at = index - 1;
		for (; at >= 0 && order[at]!.x1 > entry.x1; at--) {
			const other = order[at]!;
			const before = entry.x0 - other.x0;
			const y = from + ((to - from) * before) / (before + other.x1 - entry.x1);
			if (y > from && y < to) found.push(y);
			order[at + 1] = other;
			if (--budget.left < 0 || found.length > MAX_CROSSINGS) return undefined;
		}
		order[at + 1] = entry;
	}
	return found.sort((a, b) => a - b);
}

/** The outline under construction: each piece leads from the point it is filed under to `x`, `y`. */
class Outline {
	readonly #from = new Map<string, { x: number; y: number }[]>();
	readonly #runs = new Map<Edge, Run>();
	pieces = 0;

	/** Adds a side of a slab, as one piece with the side of the slab above on the same edge. */
	side(edge: Edge | undefined, left: boolean, x0: number, y0: number, x1: number, y1: number) {
		const run = edge && this.#runs.get(edge);
		if (run && run.left === left && run.x1 === x0 && run.y1 === y0) {
			run.x1 = x1;
			run.y1 = y1;
			return;
		}
		if (run) this.#finish(run);
		const next = { left, x0, y0, x1, y1 };
		if (edge) this.#runs.set(edge, next);
		else this.#finish(next);
	}

	/** Left sides lead down and right ones up, so the inside is always on the same hand. */
	#finish({ left, x0, y0, x1, y1 }: Run): void {
		if (left) this.add(x0, y0, x1, y1);
		else this.add(x1, y1, x0, y0);
	}

	add(x0: number, y0: number, x1: number, y1: number): void {
		if (x0 === x1 && y0 === y1) return;
		this.pieces++;
		const key = `${x0},${y0}`;
		const pieces = this.#from.get(key);
		if (pieces) pieces.push({ x: x1, y: y1 });
		else this.#from.set(key, [{ x: x1, y: y1 }]);
	}

	/** The pieces joined end to end; every point has as many arriving as leaving. */
	polygons(): RegionPoint[][] {
		for (const run of this.#runs.values()) this.#finish(run);
		this.#runs.clear();
		const out: RegionPoint[][] = [];
		for (const [start, pieces] of this.#from)
			while (pieces.length) {
				const points: RegionPoint[] = [];
				let key = start;
				do {
					const next = this.#from.get(key)?.pop();
					if (!next) break;
					points.push([next.x, next.y]);
					key = `${next.x},${next.y}`;
				} while (key !== start);
				const clean = withoutFlats(points);
				if (clean.length > 2) out.push(clean);
			}
		return out;
	}
}

const isNear = (a: RegionPoint, b: RegionPoint) => Math.hypot(a[0] - b[0], a[1] - b[1]) <= EPSILON;

/** The polygon without repeated points and without corners on a straight side. */
function withoutFlats(points: readonly RegionPoint[]): RegionPoint[] {
	let kept: RegionPoint[] = [...points];
	// The second round looks at the corners that removing others brought together.
	for (let round = 0; round < 2; round++) {
		const apart: RegionPoint[] = [];
		for (const point of kept) if (!apart.length || !isNear(apart.at(-1)!, point)) apart.push(point);
		while (apart.length > 1 && isNear(apart[0]!, apart.at(-1)!)) apart.pop();
		kept = [];
		for (const [index, point] of apart.entries()) {
			const last = kept.at(-1) ?? apart.at(-1)!;
			// Round the end comes the first corner still there, or one gone already would take this too.
			const next = apart[index + 1] ?? kept[0] ?? apart[0]!;
			const [dx, dy] = [next[0] - last[0], next[1] - last[1]];
			const [px, py] = [point[0] - last[0], point[1] - last[1]];
			const length = Math.hypot(dx, dy);
			// On the side from `last` to `next`, not on a spike that turns back.
			const along = px * dx + py * dy;
			const flat = Math.abs(px * dy - py * dx) <= EPSILON * length;
			if (!(flat && along >= 0 && along <= length * length)) kept.push(point);
		}
	}
	return kept;
}

/** Adds what of the border at `y` only the slab above or only the slab below covers. */
function addBorder(
	outline: Outline,
	y: number,
	above: readonly Span[],
	below: readonly Span[],
): void {
	const marks: { x: number; above: number; below: number }[] = [];
	for (const span of above)
		marks.push({ x: span.left1, above: 1, below: 0 }, { x: span.right1, above: -1, below: 0 });
	for (const span of below)
		marks.push({ x: span.left0, above: 0, below: 1 }, { x: span.right0, above: 0, below: -1 });
	marks.sort((a, b) => a.x - b.x);
	let inAbove = 0;
	let inBelow = 0;
	for (const [index, mark] of marks.entries()) {
		inAbove += mark.above;
		inBelow += mark.below;
		const next = marks[index + 1];
		if (!next || next.x === mark.x) continue;
		if (inAbove && !inBelow) outline.add(mark.x, y, next.x, y);
		else if (inBelow && !inAbove) outline.add(next.x, y, mark.x, y);
	}
}

/**
 * What `first` and `second` share, or `first` itself without `second`, as polygons that do not
 * cross and that either fill rule fills alike (outlines and holes run opposite ways). Undefined
 * when the budget runs out or a coordinate is out of range.
 */
export function intersectRegions(
	first: Region,
	second: Region | undefined,
	budget: RegionBudget,
): Region | undefined {
	const a = edgesOf(first, false, budget);
	const b = second ? edgesOf(second, true, budget) : undefined;
	if (!a || (second && !b)) return undefined;
	const top = Math.max(a.top, b?.top ?? -Infinity);
	const bottom = Math.min(a.bottom, b?.bottom ?? Infinity);
	if (!(top < bottom)) return { polygons: [] };
	const edges = [...a.edges, ...(b?.edges ?? [])]
		.filter((edge) => edge.y0 < bottom && edge.y1 > top)
		.sort((p, q) => p.y0 - q.y0);
	if ((budget.left -= 4 * edges.length) < 0) return undefined;
	const rows = [
		...new Set([
			top,
			bottom,
			...edges.flatMap(({ y0, y1 }) => [y0, y1]).filter((y) => y > top && y < bottom),
		]),
	].sort((p, q) => p - q);
	const outline = new Outline();
	let active: Edge[] = [];
	let waiting = 0;
	let above: Span[] = [];
	for (let row = 0; row + 1 < rows.length; row++) {
		const [from, to] = [rows[row]!, rows[row + 1]!];
		active = active.filter((edge) => edge.y1 > from);
		while (waiting < edges.length && edges[waiting]!.y0 <= from) active.push(edges[waiting++]!);
		if ((budget.left -= active.length + 1) < 0) return undefined;
		const inner = crossings(active, from, to, budget);
		if (!inner) return undefined;
		let start = from;
		for (const end of [...inner, to]) {
			if (end <= start) continue;
			if ((budget.left -= active.length) < 0) return undefined;
			const below = slab(active, start, end, first.evenOdd, second && { rule: second.evenOdd });
			addBorder(outline, start, above, below);
			for (const span of below) {
				outline.side(span.leftEdge, true, span.left0, start, span.left1, end);
				outline.side(span.rightEdge, false, span.right0, start, span.right1, end);
			}
			if (outline.pieces > MAX_PIECES) return undefined;
			above = below;
			start = end;
		}
	}
	addBorder(outline, bottom, above, []);
	return { polygons: outline.polygons() };
}

/** The inside pieces of a slab in which no two edges cross. */
function slab(
	active: readonly Edge[],
	from: number,
	to: number,
	evenOdd: boolean | undefined,
	second: { rule: boolean | undefined } | undefined,
): Span[] {
	const sides = active
		.map((edge) => ({ edge, x0: xAt(edge, from), x1: xAt(edge, to) }))
		.sort((p, q) => p.x0 + p.x1 - q.x0 - q.x1);
	const spans: Span[] = [];
	const count = [0, 0];
	const isIn = (value: number, rule: boolean | undefined) => (rule ? value % 2 !== 0 : value !== 0);
	let open: { x0: number; x1: number; edge: Edge | undefined } | undefined;
	let [x0, x1] = [-Infinity, -Infinity];
	for (const side of sides) {
		// Rounding may leave two sides that meet at a crossing a hair the wrong way round.
		x0 = Math.max(x0, side.x0);
		x1 = Math.max(x1, side.x1);
		const edge = x0 === side.x0 && x1 === side.x1 ? side.edge : undefined;
		count[side.edge.second ? 1 : 0]! += side.edge.winding;
		const inside = isIn(count[0]!, evenOdd) && (!second || isIn(count[1]!, second.rule));
		if (inside && !open) open = { x0, x1, edge };
		else if (!inside && open) {
			const last = spans.at(-1);
			// Two pieces that share a side are one.
			if (last && last.right0 === open.x0 && last.right1 === open.x1) {
				last.right0 = x0;
				last.right1 = x1;
				last.rightEdge = edge;
			} else if (x0 > open.x0 || x1 > open.x1)
				spans.push({
					...{ left0: open.x0, left1: open.x1, right0: x0, right1: x1 },
					...{ leftEdge: open.edge, rightEdge: edge },
				});
			open = undefined;
		}
	}
	return spans;
}

/** The area of a region `intersectRegions` returned. */
export function regionArea(region: Region): number {
	let sum = 0;
	for (const polygon of region.polygons)
		for (let index = 0; index < polygon.length; index++) {
			const [ax, ay] = polygon[index]!;
			const [bx, by] = polygon[(index + 1) % polygon.length]!;
			sum += ax * by - bx * ay;
		}
	return Math.abs(sum) / 2;
}
