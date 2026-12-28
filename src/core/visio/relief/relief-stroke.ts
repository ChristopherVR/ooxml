import type { FlatSubpath, Point2 } from '../solid-3d';
import type { ReliefArea } from './relief-field';
import type { ReliefEdge } from './relief-outline';
import { joinEdges } from './relief-outline';

/** The most pieces of a line that has a bevel. */
const MAX_PIECES = 4000;

/**
 * The area of lines `width` wide, which without a fill are solids of their own: they have a bevel on
 * both sides and across their ends, which Visio cuts off flat whatever the cap of the line. Undefined
 * past the most pieces.
 */
export function strokeArea(paths: readonly FlatSubpath[], width: number): ReliefArea | undefined {
	const half = width / 2;
	const area = {
		edges: [] as ReliefEdge[],
		fills: [] as ReliefArea['fills'][number][],
		reach: half,
	};
	for (const { points: all, closed } of paths) {
		const points = all.filter((p, i) => {
			const before = all[i - 1];
			return !before || Math.hypot(p.x - before.x, p.y - before.y) > 1e-9;
		});
		const [first, last] = [points[0], points[points.length - 1]];
		if (!first || !last || points.length < 2) continue;
		if (closed && points.length > 2 && Math.hypot(first.x - last.x, first.y - last.y) < 1e-9)
			points.pop();
		const ring = closed && points.length > 2;
		const count = ring ? points.length : points.length - 1;
		if (area.edges.length + 2 * count + 2 > MAX_PIECES) return undefined;
		const pieces = Array.from({ length: count }, (_, i) => {
			const [from, to] = [points[i]!, points[(i + 1) % points.length]!];
			const length = Math.hypot(to.x - from.x, to.y - from.y);
			// Beside it on the left.
			return { from, to, length, x: (from.y - to.y) / length, y: (to.x - from.x) / length };
		});
		/** One side of the line, seen from the middle of it: its edges run back to where they start. */
		const side = (turn: 1 | -1) => {
			const own = pieces.map((piece) => ({
				...piece,
				x: turn * piece.x,
				y: turn * piece.y,
			}));
			return own.map((piece, i) => {
				const neighbour = (step: number) =>
					own[ring ? (i + step + count) % count : i + step] as (typeof own)[number] | undefined;
				return { piece, before: neighbour(-1), after: neighbour(1) };
			});
		};
		const across = (turn: 1 | -1, at: Point2, x: number, y: number) => ({
			from: { x: at.x + turn * y * half, y: at.y - turn * x * half },
			to: { x: at.x - turn * y * half, y: at.y + turn * x * half },
			x,
			y,
			length: width,
		});
		const [head, tail] = [pieces[0]!, pieces[count - 1]!];
		// At its ends a line is cut across; `x` and `y` lead into it.
		const start = across(1, first, head.y, -head.x);
		const end = across(1, last, -tail.y, tail.x);
		const outer: ReliefEdge[] = [];
		for (const turn of [1, -1] as const)
			for (const { piece, before, after } of side(turn)) {
				// Outwards is the way of `piece`; the bevel goes the other way.
				const inward = (p: Point2 & { length: number }) => ({ ...p, x: -p.x, y: -p.y });
				const own = inward(piece);
				const [fromMitre, fromFacing] = joinEdges(
					own,
					before ? inward(before) : ring ? own : start,
				);
				const [toMitre, toFacing] = joinEdges(own, after ? inward(after) : ring ? own : end);
				outer.push({
					from: { x: piece.from.x - fromMitre.x * half, y: piece.from.y - fromMitre.y * half },
					to: { x: piece.to.x - toMitre.x * half, y: piece.to.y - toMitre.y * half },
					x: own.x,
					y: own.y,
					fromMitre,
					toMitre,
					fromFacing,
					toFacing,
				});
			}
		if (!ring) {
			// The ends of the line itself stay where they are: only its sides are moved from the middle.
			for (const [i, at] of [
				[0, first],
				[count, first],
				[count - 1, last],
				[2 * count - 1, last],
			] as const) {
				const edge = outer[i]!;
				const moved = { x: at.x - edge.x * half, y: at.y - edge.y * half };
				if (at === first) edge.from = moved;
				else edge.to = moved;
			}
			for (const cap of [start, end]) {
				const own = { x: cap.x, y: cap.y };
				const beside = (at: Point2) => {
					const middle = cap === start ? first : last;
					const [x, y] = [(middle.x - at.x) / half, (middle.y - at.y) / half];
					return { x: x + own.x, y: y + own.y };
				};
				outer.push({
					from: cap.from,
					to: cap.to,
					...own,
					fromMitre: beside(cap.from),
					toMitre: beside(cap.to),
					fromFacing: own,
					toFacing: own,
				});
			}
		}
		area.edges.push(...outer);
		for (let i = 0; i < count; i++) {
			const [a, b] = [outer[i]!, outer[count + i]!];
			const corners = [a.from, a.to, b.to, b.from];
			area.fills.push(corners.map((from, k) => ({ from, to: corners[(k + 1) % 4]! })));
		}
	}
	return area;
}

/** Corners of a round joint. */
const ROUND = 24;
/**
 * The pieces of lines `width` wide as polygons that run the same way around; with round ends and
 * corners, or as they have in a solid (`strokeArea`). Undefined past the most pieces.
 */
export function roundStroke(
	paths: readonly FlatSubpath[],
	width: number,
	round: boolean,
): Point2[][] | undefined {
	if (!round) return strokeArea(paths, width)?.fills.map((edges) => edges.map(({ from }) => from));
	const half = width / 2;
	const result: Point2[][] = [];
	for (const { points, closed } of paths) {
		if (result.length + 2 * points.length > MAX_PIECES) return undefined;
		for (const [i, p] of points.entries()) {
			result.push(
				Array.from({ length: ROUND }, (_, k) => {
					const angle = (2 * Math.PI * k) / ROUND;
					return { x: p.x + half * Math.cos(angle), y: p.y + half * Math.sin(angle) };
				}),
			);
			const q = points[i + 1] ?? (closed ? points[0]! : p);
			const long = Math.hypot(q.x - p.x, q.y - p.y);
			if (!long) continue;
			const [x, y] = [((p.y - q.y) / long) * half, ((q.x - p.x) / long) * half];
			result.push([
				{ x: p.x - x, y: p.y - y },
				{ x: q.x - x, y: q.y - y },
				{ x: q.x + x, y: q.y + y },
				{ x: p.x + x, y: p.y + y },
			]);
		}
	}
	return result;
}
