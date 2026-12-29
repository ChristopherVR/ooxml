import {
	boxesMeet,
	boxOf,
	CURVE_TOLERANCE,
	distanceBetween,
	mix,
	partOf,
	pointOn,
	type CurvePiece,
} from './curve-piece';
import type { Point2 } from './svg-path-types';

const FULL = 2 * Math.PI;

/**
 * The parameters in 0 to 1 where `value`, a signed distance along a curve, is nothing. A curve that
 * only touches, or crosses twice within the tolerance, counts once, at the place it comes nearest.
 */
function zeros(value: (t: number) => number, samples: number, tolerance: number): number[] {
	const result: number[] = [];
	const values = Array.from({ length: samples + 1 }, (_, i) => value(i / samples));
	const touching = new Set<number>();
	for (let i = 1; i < samples; i++) {
		const [before, here, after] = [values[i - 1]!, values[i]!, values[i + 1]!];
		const sign = here < 0 ? -1 : 1;
		const least = here * sign <= before * sign && here * sign <= after * sign;
		const most = here * sign >= before * sign && here * sign >= after * sign;
		if (!least && !most) continue;
		// The turning point between the samples, by golden section.
		const way = least ? sign : -sign;
		let low = (i - 1) / samples,
			high = (i + 1) / samples;
		for (let step = 0; step < 60; step++) {
			const a = high - (high - low) * 0.618033988749895,
				b = low + (high - low) * 0.618033988749895;
			if (value(a) * way < value(b) * way) high = b;
			else low = a;
		}
		const at = (low + high) / 2;
		if (Math.abs(value(at)) > tolerance) {
			// A dip through nothing between two samples has a crossing on each side.
			const turn = value(at);
			if (turn < 0 !== here < 0)
				for (const [from, to] of [
					[(i - 1) / samples, at],
					[at, (i + 1) / samples],
				] as const)
					if (value(to) < 0 !== value(from) < 0) result.push(crossing(value, from, to));
			continue;
		}
		result.push(at);
		touching.add(i - 1).add(i);
	}
	for (let i = 0; i < samples; i++) {
		if (touching.has(i)) continue;
		if (values[i]! < 0 !== values[i + 1]! < 0)
			result.push(crossing(value, i / samples, (i + 1) / samples));
	}
	return result;
}
function crossing(value: (t: number) => number, from: number, to: number): number {
	const negative = value(from) < 0;
	let low = from,
		high = to;
	for (let step = 0; step < 52; step++) {
		const middle = (low + high) / 2;
		if (value(middle) < 0 === negative) low = middle;
		else high = middle;
	}
	return (low + high) / 2;
}

/** Where one coordinate of a Bezier turns back. */
function turns(p: number, q: number, r: number, s: number): number[] {
	const a = s - 3 * r + 3 * q - p,
		b = 2 * (r - 2 * q + p),
		c = q - p;
	const inner = b * b - 4 * a * c;
	if (inner < 0) return [];
	// Both roots without taking nearly equal numbers from each other.
	const far = -(b + (b < 0 ? -1 : 1) * Math.sqrt(inner)) / 2;
	return [far / a, c / far].filter((t) => t > 1e-9 && t < 1 - 1e-9).sort((x, y) => x - y);
}

/** Where a piece meets the line through `origin` along the unit vector `along`. */
export function lineCrossings(piece: CurvePiece, origin: Point2, along: Point2): number[] {
	const side = (p: Point2) => (p.x - origin.x) * along.y - (p.y - origin.y) * along.x;
	if (piece.kind === 'line') {
		const a = side(piece.points[0]),
			b = side(piece.points[1]);
		return a < 0 !== b < 0 ? [a / (a - b)] : [];
	}
	if (piece.kind === 'cubic') {
		// Between the places where it turns back the distance only rises or falls.
		const value = (t: number) => side(pointOn(piece, t));
		const [p, q, r, s] = piece.points.map(side) as [number, number, number, number];
		const at = [0, ...turns(p, q, r, s), 1];
		const values = at.map(value);
		const near = values.map(
			(far, i) => i > 0 && i < at.length - 1 && Math.abs(far) <= CURVE_TOLERANCE,
		);
		return at.flatMap((t, i) => {
			if (near[i]) return [t];
			const apart = i + 1 < at.length && !near[i + 1] && values[i]! < 0 !== values[i + 1]! < 0;
			return apart ? [crossing(value, t, at[i + 1]!)] : [];
		});
	}
	const c = side(piece.center),
		a = piece.u.x * along.y - piece.u.y * along.x,
		b = piece.v.x * along.y - piece.v.y * along.x;
	const reach = Math.hypot(a, b);
	if (Math.abs(c) > reach + CURVE_TOLERANCE || !(reach > 0)) return [];
	const middle = Math.atan2(b, a),
		half = reach - Math.abs(c) < CURVE_TOLERANCE ? 0 : Math.acos(-c / reach);
	const angles = half ? [middle - half, middle + half] : [c > 0 ? middle + Math.PI : middle];
	return angles.flatMap((angle) => anglesOn(piece, angle));
}

/** The parameters at which an arc passes the angle, ends included. */
function anglesOn(piece: Extract<CurvePiece, { kind: 'arc' }>, angle: number): number[] {
	const low = Math.min(piece.from, piece.to),
		high = Math.max(piece.from, piece.to);
	const result: number[] = [];
	for (
		let at = angle - Math.floor((angle - low) / FULL + 1e-9) * FULL;
		at <= high + 1e-9;
		at += FULL
	)
		result.push(Math.min(1, Math.max(0, (at - piece.from) / (piece.to - piece.from))));
	return result;
}

/**
 * How far along the ray from `origin` in the direction `along` (a unit vector) a piece crosses it, or
 * `undefined` where it only touches the ray or ends on it, so that the crossings cannot be counted.
 */
export function rayCrossings(
	piece: CurvePiece,
	origin: Point2,
	along: Point2,
	from: number,
): number[] | undefined {
	const side = (p: Point2) => (p.x - origin.x) * along.y - (p.y - origin.y) * along.x;
	const ahead = (p: Point2) => (p.x - origin.x) * along.x + (p.y - origin.y) * along.y;
	for (const t of [0, 1]) {
		const end = pointOn(piece, t);
		if (Math.abs(side(end)) <= CURVE_TOLERANCE && ahead(end) > from) return undefined;
	}
	const result: number[] = [];
	for (const t of lineCrossings(piece, origin, along)) {
		const at = ahead(pointOn(piece, t));
		if (!(at > from)) continue;
		// On both sides of a crossing the piece lies on another side of the ray.
		const step = 1e-4;
		if (side(pointOn(piece, t - step)) < 0 === side(pointOn(piece, t + step)) < 0) return undefined;
		result.push(at);
	}
	return result;
}

/** A point as the angle and the distance from the ellipse of an arc, in shares of its radii. */
function onEllipse(piece: Extract<CurvePiece, { kind: 'arc' }>) {
	const { center, u, v } = piece;
	const area = u.x * v.y - u.y * v.x;
	return (p: Point2) => {
		const dx = p.x - center.x,
			dy = p.y - center.y;
		return { x: (dx * v.y - dy * v.x) / area, y: (u.x * dy - u.y * dx) / area };
	};
}

/** The parameter at which a piece passes through the point, if it does. */
function parameterAt(piece: CurvePiece, point: Point2): number | undefined {
	const near = (t: number) => distanceBetween(pointOn(piece, t), point) <= CURVE_TOLERANCE;
	if (near(0)) return 0;
	if (near(1)) return 1;
	if (piece.kind === 'line') {
		const [a, b] = piece.points;
		const dx = b.x - a.x,
			dy = b.y - a.y;
		const t = ((point.x - a.x) * dx + (point.y - a.y) * dy) / (dx * dx + dy * dy);
		return t > 0 && t < 1 && near(t) ? t : undefined;
	}
	if (piece.kind === 'arc') {
		const p = onEllipse(piece)(point);
		return anglesOn(piece, Math.atan2(p.y, p.x)).find(near);
	}
	// The nearest place of a cubic: the best of the samples, then closer in.
	let best = 0,
		least = Infinity;
	for (let i = 0; i <= 32; i++) {
		const far = distanceBetween(pointOn(piece, i / 32), point);
		if (far < least) [best, least] = [i / 32, far];
	}
	let low = Math.max(0, best - 1 / 32),
		high = Math.min(1, best + 1 / 32);
	for (let step = 0; step < 50; step++) {
		const a = low + (high - low) / 3,
			b = high - (high - low) / 3;
		if (distanceBetween(pointOn(piece, a), point) < distanceBetween(pointOn(piece, b), point))
			high = b;
		else low = a;
	}
	const at = (low + high) / 2;
	return near(at) ? at : undefined;
}

/** Where two pieces cross or touch: the parameter on each. `spend` is told of the work done. */
export function pieceCrossings(
	a: CurvePiece,
	b: CurvePiece,
	spend: () => void,
): [number, number][] {
	const result: [number, number][] = [];
	for (const [t, end] of [
		[0, pointOn(a, 0)],
		[1, pointOn(a, 1)],
	] as const) {
		const other = parameterAt(b, end);
		if (other !== undefined) result.push([t, other]);
	}
	for (const [t, end] of [
		[0, pointOn(b, 0)],
		[1, pointOn(b, 1)],
	] as const) {
		const other = parameterAt(a, end);
		if (other !== undefined) result.push([other, t]);
	}
	if (a.kind === 'line' || b.kind === 'line') {
		const [line, curve, swap] = a.kind === 'line' ? [a, b, false] : [b, a, true];
		const [from, to] = (line as Extract<CurvePiece, { kind: 'line' }>).points;
		const length = distanceBetween(from, to);
		const along = { x: (to.x - from.x) / length, y: (to.y - from.y) / length };
		if (curve.kind === 'line') {
			// Lines along each other meet at their ends only, which are found above.
			const [p, q] = curve.points;
			const turn = (q.x - p.x) * along.y - (q.y - p.y) * along.x;
			if (Math.abs(turn) < 1e-9 * distanceBetween(p, q)) return result;
		}
		for (const at of lineCrossings(curve, from, along)) {
			const p = pointOn(curve, at);
			const t = ((p.x - from.x) * along.x + (p.y - from.y) * along.y) / length;
			if (t > 0 && t < 1) result.push(swap ? [at, t] : [t, at]);
		}
		return result;
	}
	if (a.kind === 'arc' || b.kind === 'arc') {
		const [arc, curve, swap] = a.kind === 'arc' ? [a, b, false] : [b, a, true];
		const ellipse = arc as Extract<CurvePiece, { kind: 'arc' }>;
		const read = onEllipse(ellipse);
		const size = Math.min(
			Math.hypot(ellipse.u.x, ellipse.u.y),
			Math.hypot(ellipse.v.x, ellipse.v.y),
		);
		const value = (t: number) => {
			const p = read(pointOn(curve, t));
			return (Math.hypot(p.x, p.y) - 1) * size;
		};
		spend();
		if ([0.05, 0.21, 0.5, 0.77, 0.93].every((t) => Math.abs(value(t)) < 1e-8)) return result;
		for (const at of zeros(value, 48, CURVE_TOLERANCE)) {
			const p = read(pointOn(curve, at));
			for (const t of anglesOn(ellipse, Math.atan2(p.y, p.x)))
				result.push(swap ? [at, t] : [t, at]);
		}
		return result;
	}
	cubicCrossings(a, b, result, spend);
	return result;
}

/**
 * Where a Bezier crosses itself. Between two places where it turns back in x it cannot, so those
 * stretches are compared with each other.
 */
export function selfCrossings(piece: CurvePiece, spend: () => void): number[] {
	if (piece.kind !== 'cubic') return [];
	const [p, q, r, s] = piece.points;
	const at = [0, ...turns(p.x, q.x, r.x, s.x), 1];
	const parts = at
		.slice(1)
		.map((end, i) => ({ from: at[i]!, end, part: partOf(piece, at[i]!, end) }));
	const result: number[] = [];
	for (let i = 0; i < parts.length; i++)
		for (let j = i + 1; j < parts.length; j++) {
			const x = parts[i]!,
				y = parts[j]!;
			for (const [s, t] of pieceCrossings(x.part, y.part, spend)) {
				const [one, two] = [x.from + (x.end - x.from) * s, y.from + (y.end - y.from) * t];
				if (two - one > 1e-6) result.push(one, two);
			}
		}
	return result;
}

type Range = readonly [piece: CurvePiece, from: number, to: number];
/** Two Beziers: halve both where their boxes meet until each part is all but straight. */
function cubicCrossings(
	a: CurvePiece,
	b: CurvePiece,
	result: [number, number][],
	spend: () => void,
) {
	const same = (x: CurvePiece, y: CurvePiece) =>
		[0.1, 0.3, 0.5, 0.8].every((t) => parameterAt(y, pointOn(x, t)) !== undefined);
	if (same(a, b) || same(b, a)) return;
	const straight = (piece: CurvePiece) => {
		const p = pointOn(piece, 0),
			q = pointOn(piece, 1);
		return [0.25, 0.5, 0.75].every((t) => distanceBetween(pointOn(piece, t), mix(p, q, t)) < 1e-7);
	};
	const pending: [Range, Range][] = [
		[
			[a, 0, 1],
			[b, 0, 1],
		],
	];
	while (pending.length) {
		spend();
		const [one, two] = pending.pop()!;
		if (!boxesMeet(boxOf(one[0]), boxOf(two[0]), CURVE_TOLERANCE)) continue;
		const plain = [straight(one[0]), straight(two[0])] as const;
		if (plain[0] && plain[1]) {
			const [p, q, r, s] = [
				pointOn(one[0], 0),
				pointOn(one[0], 1),
				pointOn(two[0], 0),
				pointOn(two[0], 1),
			];
			const turn = (q.x - p.x) * (s.y - r.y) - (q.y - p.y) * (s.x - r.x);
			if (turn === 0) continue;
			const t = ((r.x - p.x) * (s.y - r.y) - (r.y - p.y) * (s.x - r.x)) / turn,
				w = ((r.x - p.x) * (q.y - p.y) - (r.y - p.y) * (q.x - p.x)) / turn;
			if (t < -1e-6 || t > 1 + 1e-6 || w < -1e-6 || w > 1 + 1e-6) continue;
			result.push([one[1] + (one[2] - one[1]) * t, two[1] + (two[2] - two[1]) * w]);
			continue;
		}
		const halves = ([piece, from, to]: Range, whole: boolean): Range[] =>
			whole
				? [[piece, from, to]]
				: [
						[partOf(piece, 0, 0.5), from, (from + to) / 2],
						[partOf(piece, 0.5, 1), (from + to) / 2, to],
					];
		for (const x of halves(one, plain[0]))
			for (const y of halves(two, plain[1])) pending.push([x, y]);
	}
}
