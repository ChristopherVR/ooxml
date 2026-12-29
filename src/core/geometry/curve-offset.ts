import { lineCrossings, pieceCrossings } from './curve-crossings';
import { CURVE_TOLERANCE, distanceBetween, pointOn, type CurvePiece } from './curve-piece';
import type { Point2 } from './svg-path-types';

/** Why an outline has no line at the asked distance. */
export class CurveOffsetError extends Error {
	constructor(readonly reason: 'curve' | 'distance') {
		super(reason);
	}
}
type Arc = Extract<CurvePiece, { kind: 'arc' }>;

/** How far a curve that stands for the line beside another may be off, in inches. */
const FIT = 1e-4;

/** The speed of a curve at a parameter, and how fast that changes. */
function motion(piece: CurvePiece, t: number): [speed: Point2, change: Point2] {
	const add = (parts: readonly (readonly [number, Point2])[]): Point2 => ({
		x: parts.reduce((sum, [share, p]) => sum + share * p.x, 0),
		y: parts.reduce((sum, [share, p]) => sum + share * p.y, 0),
	});
	if (piece.kind === 'arc') {
		const sweep = piece.to - piece.from;
		const cos = Math.cos(piece.from + sweep * t),
			sin = Math.sin(piece.from + sweep * t);
		return [
			add([
				[-sin * sweep, piece.u],
				[cos * sweep, piece.v],
			]),
			add([
				[-cos * sweep * sweep, piece.u],
				[-sin * sweep * sweep, piece.v],
			]),
		];
	}
	if (piece.kind === 'line') {
		const [p, q] = piece.points;
		return [
			{ x: q.x - p.x, y: q.y - p.y },
			{ x: 0, y: 0 },
		];
	}
	const [p, q, r, s] = piece.points;
	const m = 1 - t;
	return [
		add([
			[-3 * m * m, p],
			[3 * m * m - 6 * m * t, q],
			[6 * m * t - 3 * t * t, r],
			[3 * t * t, s],
		]),
		add([
			[6 * m, p],
			[6 * t - 12 * m, q],
			[6 * m - 12 * t, r],
			[6 * t, s],
		]),
	];
}

/** Beziers beside an ellipse or a Bezier, halved until they keep the distance. */
function fitted(
	piece: CurvePiece,
	distance: number,
	from: number,
	to: number,
	depth = 0,
): CurvePiece[] {
	const at = (t: number) => {
		const [speed, change] = motion(piece, t);
		const rate = Math.hypot(speed.x, speed.y);
		if (!(rate > 1e-9)) throw new CurveOffsetError('curve');
		// The line beside a bend tighter than the distance turns back on itself.
		const bend = (speed.x * change.y - speed.y * change.x) / rate ** 3;
		if (!(1 - bend * distance > 1e-6)) throw new CurveOffsetError('distance');
		const p = pointOn(piece, t);
		const reach = ((to - from) / 3) * (1 - bend * distance);
		return {
			point: {
				x: p.x - (speed.y / rate) * distance,
				y: p.y + (speed.x / rate) * distance,
			},
			handle: { x: speed.x * reach, y: speed.y * reach },
		};
	};
	const a = at(from),
		b = at(to),
		middle = (from + to) / 2;
	const curve: CurvePiece = {
		kind: 'cubic',
		points: [
			a.point,
			{ x: a.point.x + a.handle.x, y: a.point.y + a.handle.y },
			{ x: b.point.x - b.handle.x, y: b.point.y - b.handle.y },
			b.point,
		],
	};
	if (
		[0.25, 0.5, 0.75].every(
			(t) => distanceBetween(pointOn(curve, t), at(from + (to - from) * t).point) < FIT,
		)
	)
		return [curve];
	if (depth > 8) throw new CurveOffsetError('curve');
	return [
		...fitted(piece, distance, from, middle, depth + 1),
		...fitted(piece, distance, middle, to, depth + 1),
	];
}

/** A piece moved sideways; nothing is left of an arc whose radius is the distance. */
function shifted(piece: CurvePiece, distance: number): CurvePiece[] {
	if (piece.kind === 'line') {
		const [a, b] = piece.points;
		const length = distanceBetween(a, b);
		const x = (-(b.y - a.y) / length) * distance,
			y = ((b.x - a.x) / length) * distance;
		return [
			{
				kind: 'line',
				points: [
					{ x: a.x + x, y: a.y + y },
					{ x: b.x + x, y: b.y + y },
				],
			},
		];
	}
	if (piece.kind === 'cubic') return fitted(piece, distance, 0, 1);
	const { u, v } = piece;
	const radius = Math.hypot(u.x, u.y);
	if (
		Math.abs(radius - Math.hypot(v.x, v.y)) > 1e-6 * radius ||
		Math.abs(u.x * v.x + u.y * v.y) > 1e-6 * radius * radius
	)
		return fitted(piece, distance, 0, 1);
	const anticlockwise = u.x * v.y - u.y * v.x > 0 === piece.to > piece.from;
	const next = radius + (anticlockwise ? -distance : distance);
	if (next < -CURVE_TOLERANCE) throw new CurveOffsetError('distance');
	if (next <= CURVE_TOLERANCE) return [];
	const scale = next / radius;
	return [
		{ ...piece, u: { x: u.x * scale, y: u.y * scale }, v: { x: v.x * scale, y: v.y * scale } },
	];
}

/** The angle of an arc at a point of its circle, nearest to `near`. */
function angleAt(arc: Arc, point: Point2, near: number): number {
	const dx = point.x - arc.center.x,
		dy = point.y - arc.center.y;
	const angle = Math.atan2(dx * arc.v.x + dy * arc.v.y, dx * arc.u.x + dy * arc.u.y);
	return angle + Math.round((near - angle) / (2 * Math.PI)) * 2 * Math.PI;
}

/** Where the lines or circles of two neighbours meet, nearest to where their corner was. */
function corner(a: CurvePiece, b: CurvePiece, near: Point2): Point2 {
	// Beside a free curve and its neighbour the corner lies on no line that could be drawn out.
	if (a.kind === 'cubic' || b.kind === 'cubic') throw new CurveOffsetError('curve');
	const whole = (piece: CurvePiece): CurvePiece =>
		piece.kind === 'arc' ? { ...piece, from: 0, to: 2 * Math.PI } : piece;
	const found: Point2[] = [];
	const line = a.kind === 'line' ? a : b.kind === 'line' ? b : undefined;
	if (line) {
		const other = line === a ? b : a;
		const [p, q] = line.points;
		const length = distanceBetween(p, q);
		const along = { x: (q.x - p.x) / length, y: (q.y - p.y) / length };
		if (other.kind === 'line') {
			const [r, s] = other.points;
			const turn = (s.x - r.x) * along.y - (s.y - r.y) * along.x;
			if (Math.abs(turn) > 1e-9 * distanceBetween(r, s)) {
				const t = ((p.x - r.x) * along.y - (p.y - r.y) * along.x) / turn;
				found.push({ x: r.x + (s.x - r.x) * t, y: r.y + (s.y - r.y) * t });
			}
		} else
			for (const t of lineCrossings(whole(other), p, along)) found.push(pointOn(whole(other), t));
	} else
		for (const [t] of pieceCrossings(whole(a), whole(b), () => {}))
			found.push(pointOn(whole(a), t));
	const best = found.sort((p, q) => distanceBetween(p, near) - distanceBetween(q, near))[0];
	if (!best) throw new CurveOffsetError('distance');
	return best;
}

/**
 * The outline at `distance` to the left of an outline (to the right when it is below nothing), with its
 * corners drawn out to where the neighbours meet. What lies beside an ellipse or a Bezier is neither;
 * Beziers that keep the distance to 0.0001 inch stand for it. It throws where the distance leaves
 * nothing of one of the pieces.
 */
export function offsetOutline(pieces: readonly CurvePiece[], distance: number): CurvePiece[] {
	const beside = pieces.flatMap((piece) =>
		shifted(piece, distance).map((moved) => ({ moved, corner: pointOn(piece, 1) })),
	);
	const moved = beside.map((item) => item.moved);
	if (!moved.length) throw new CurveOffsetError('distance');
	const closed =
		distanceBetween(pointOn(pieces[0]!, 0), pointOn(pieces.at(-1)!, 1)) <= CURVE_TOLERANCE * 3;
	const starts = moved.map((piece) => pointOn(piece, 0)),
		ends = moved.map((piece) => pointOn(piece, 1));
	for (let i = 0; i < moved.length; i++) {
		const j = (i + 1) % moved.length;
		if (j === 0 && !closed) break;
		if (distanceBetween(ends[i]!, starts[j]!) <= CURVE_TOLERANCE * 3) continue;
		if (moved.length === 1) throw new CurveOffsetError('distance');
		ends[i] = starts[j] = corner(moved[i]!, moved[j]!, beside[i]!.corner);
	}
	return moved.map((piece, i): CurvePiece => {
		const start = starts[i]!,
			end = ends[i]!;
		if (piece.kind === 'line') {
			const [a, b] = piece.points;
			const ahead = (end.x - start.x) * (b.x - a.x) + (end.y - start.y) * (b.y - a.y);
			if (!(ahead > CURVE_TOLERANCE * distanceBetween(a, b)))
				throw new CurveOffsetError('distance');
			return { kind: 'line', points: [start, end] };
		}
		if (piece.kind === 'cubic') return piece;
		const arc = piece;
		const from = angleAt(arc, start, arc.from),
			to = angleAt(arc, end, arc.to);
		if (from === to || to > from !== arc.to > arc.from) throw new CurveOffsetError('distance');
		return { ...arc, from, to };
	});
}
