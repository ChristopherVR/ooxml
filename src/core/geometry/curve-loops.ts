import {
	boxOf,
	CURVE_TOLERANCE,
	distanceBetween,
	pointOn,
	type CurveBox,
	type CurvePiece,
} from './curve-piece';
import type { Point2 } from './svg-path-types';

/** Pieces that follow each other. */
export type CurveLoop = readonly CurvePiece[];

const cross = (a: Point2, b: Point2) => a.x * b.y - a.y * b.x;
const minus = (a: Point2, b: Point2): Point2 => ({ x: a.x - b.x, y: a.y - b.y });
/** The area a piece adds to its outline, above nothing when the outline runs anticlockwise. */
function areaUnder(piece: CurvePiece): number {
	const start = pointOn(piece, 0),
		end = pointOn(piece, 1);
	if (piece.kind === 'line') return cross(start, end) / 2;
	if (piece.kind === 'arc')
		return (
			(cross(piece.center, minus(end, start)) + cross(piece.u, piece.v) * (piece.to - piece.from)) /
			2
		);
	const [p, q, r, s] = piece.points;
	const [pq, qr, rs] = [minus(q, p), minus(r, q), minus(s, r)];
	const at = (t: number) => {
		const m = 1 - t;
		const speed = {
			x: 3 * (m * m * pq.x + 2 * m * t * qr.x + t * t * rs.x),
			y: 3 * (m * m * pq.y + 2 * m * t * qr.y + t * t * rs.y),
		};
		return cross(pointOn(piece, t), speed);
	};
	// Three points of Gauss, exact for the fifth degree of this product.
	const away = Math.sqrt(0.6) / 2;
	return (5 * at(0.5 - away) + 8 * at(0.5) + 5 * at(0.5 + away)) / 36;
}
/** The area inside an outline, below nothing when it runs clockwise. */
export const outlineArea = (pieces: CurveLoop) =>
	pieces.reduce((sum, piece) => sum + areaUnder(piece), 0);
export function boxOfLoop(loop: CurveLoop): CurveBox {
	const box: CurveBox = { minX: Infinity, minY: Infinity, maxX: -Infinity, maxY: -Infinity };
	for (const piece of loop) {
		const own = boxOf(piece);
		box.minX = Math.min(box.minX, own.minX);
		box.minY = Math.min(box.minY, own.minY);
		box.maxX = Math.max(box.maxX, own.maxX);
		box.maxY = Math.max(box.maxY, own.maxY);
	}
	return box;
}

/** Whether a ray could meet what lies in the box. */
export function rayMayMeet(box: CurveBox, origin: Point2, along: Point2): boolean {
	const room = CURVE_TOLERANCE * 2;
	let left = false,
		right = false,
		ahead = false;
	for (const x of [box.minX - room, box.maxX + room])
		for (const y of [box.minY - room, box.maxY + room]) {
			const side = (x - origin.x) * along.y - (y - origin.y) * along.x;
			if (side >= 0) left = true;
			if (side <= 0) right = true;
			if ((x - origin.x) * along.x + (y - origin.y) * along.y > 0) ahead = true;
		}
	return left && right && ahead;
}

/** Whether `b` goes on along the ellipse of `a`. */
export function sameCurve(a: CurvePiece, b: CurvePiece): boolean {
	return (
		a.kind === 'arc' &&
		b.kind === 'arc' &&
		distanceBetween(a.center, b.center) < 1e-7 &&
		distanceBetween(a.u, b.u) < 1e-7 &&
		distanceBetween(a.v, b.v) < 1e-7 &&
		Math.abs(Math.sin((a.to - b.from) / 2)) < 1e-6 &&
		a.to > a.from === b.to > b.from
	);
}
/** Arcs that go on along one ellipse as one, but never so much of it that its ends all but meet. */
export function joinArcs(pieces: readonly CurvePiece[]): CurvePiece[] {
	const result: CurvePiece[] = [];
	const join = (a: CurvePiece | undefined, b: CurvePiece | undefined): CurvePiece | undefined => {
		if (!a || !b || a === b || a.kind !== 'arc' || b.kind !== 'arc' || !sameCurve(a, b))
			return undefined;
		const to = a.to + b.to - b.from;
		return Math.abs(to - a.from) <= 1.75 * Math.PI ? { ...a, to } : undefined;
	};
	for (const piece of pieces) {
		const joined = join(result.at(-1), piece);
		if (joined) result[result.length - 1] = joined;
		else result.push(piece);
	}
	const first = result[0];
	if (first && distanceBetween(pointOn(result.at(-1)!, 1), pointOn(first, 0)) < 1e-5) {
		const joined = join(result.at(-1), first);
		if (joined) {
			result.pop();
			result[0] = joined;
		}
	}
	return result;
}
