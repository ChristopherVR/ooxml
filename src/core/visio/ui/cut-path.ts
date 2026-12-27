import type { VisioMatrix } from '../model';
import { flattenPath, polygonData, type Point2 } from '../solid-3d';

/** What a line leaves of an outline, from where the outline comes in over it to where it goes out. */
interface Piece {
	points: Point2[];
	next?: Piece;
}

/**
 * The part of a filled path, moved by `m`, that lies where `a * x + b * y + c` is not negative, closed
 * along that line. What falls apart becomes outlines of their own, so that a line around them does not
 * join them. Curves become polylines; `undefined` for data that cannot be read.
 */
export function cutVisioPath(
	path: string,
	[p, q, r, s, e, f]: VisioMatrix,
	[a, b, c]: readonly [number, number, number],
): string | undefined {
	const parts = flattenPath(path);
	if (!parts) return undefined;
	const side = ({ x, y }: Point2) => a * x + b * y + c;
	const rings: Point2[][] = [];
	const crossings: { at: number; piece: Piece; enters: boolean }[] = [];
	const pieces: Piece[] = [];
	for (const { points } of parts) {
		const moved = points.map(({ x, y }) => ({ x: p * x + r * y + e, y: q * x + s * y + f }));
		const outside = moved.findIndex((point) => side(point) < 0);
		if (outside < 0) {
			rings.push(moved);
			continue;
		}
		let piece: Piece | undefined;
		let from = moved[outside]!;
		// Once around, from a point beyond the line and back to it.
		for (let index = 1; index <= moved.length; index++) {
			const to = moved[(outside + index) % moved.length]!;
			const [was, is] = [side(from), side(to)];
			if (was < 0 !== is < 0) {
				const t = was / (was - is);
				const point = { x: from.x + (to.x - from.x) * t, y: from.y + (to.y - from.y) * t };
				if (!piece) pieces.push((piece = { points: [] }));
				piece.points.push(point);
				crossings.push({ at: b * point.x - a * point.y, piece, enters: is >= 0 });
				if (is < 0) piece = undefined;
			}
			if (is >= 0) piece!.points.push(to);
			from = to;
		}
	}
	// Between two crossings that answer each other the path is filled right up to the line.
	const open: typeof crossings = [];
	for (const crossing of crossings.sort((one, other) => one.at - other.at)) {
		const last = open.at(-1);
		if (!last || last.enters === crossing.enters) {
			open.push(crossing);
			continue;
		}
		open.pop();
		const [into, out] = crossing.enters ? [crossing, last] : [last, crossing];
		out.piece.next = into.piece;
	}
	const joined = new Set<Piece>();
	for (const piece of pieces) {
		const ring: Point2[] = [];
		for (let next: Piece | undefined = piece; next && !joined.has(next); next = next.next) {
			joined.add(next);
			ring.push(...next.points);
		}
		// Where it only touches the line nothing is left.
		if (ring.some((point) => side(point) > 1e-6)) rings.push(ring);
	}
	return rings.map((ring) => polygonData(ring, true)).join(' ');
}
