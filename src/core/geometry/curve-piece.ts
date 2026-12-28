import { cubicRange, svgArcCenter } from './svg-path-curves';
import { tokenizeSvgPath } from './svg-path-tokens';
import type { Point2 } from './svg-path-types';

/**
 * A piece of an outline, run from parameter 0 to 1: a straight line, an arc of an ellipse (`center +
 * u cos a + v sin a`, for the angles `from` to `to`, with `u` and `v` any two conjugate radii, so that
 * every affine map of an arc is an arc again) or a cubic Bezier.
 */
export type CurvePiece =
	| { readonly kind: 'line'; readonly points: readonly [Point2, Point2] }
	| {
			readonly kind: 'arc';
			readonly center: Point2;
			readonly u: Point2;
			readonly v: Point2;
			readonly from: number;
			readonly to: number;
	  }
	| { readonly kind: 'cubic'; readonly points: readonly [Point2, Point2, Point2, Point2] };

export interface CurveBox {
	minX: number;
	minY: number;
	maxX: number;
	maxY: number;
}
/** `a, b, c, d, e, f` of the usual affine matrix. */
export type CurveMatrix = readonly [number, number, number, number, number, number];

/** Two points nearer than this are one point; drawings hold coordinates to about 1e-9. */
export const CURVE_TOLERANCE = 1e-6;

export const mix = (a: Point2, b: Point2, t: number): Point2 => ({
	x: a.x + (b.x - a.x) * t,
	y: a.y + (b.y - a.y) * t,
});
export const distanceBetween = (a: Point2, b: Point2) => Math.hypot(a.x - b.x, a.y - b.y);

export function pointOn(piece: CurvePiece, t: number): Point2 {
	if (piece.kind === 'line') return mix(piece.points[0], piece.points[1], t);
	if (piece.kind === 'arc') {
		const angle = piece.from + (piece.to - piece.from) * t;
		const cos = Math.cos(angle),
			sin = Math.sin(angle);
		return {
			x: piece.center.x + piece.u.x * cos + piece.v.x * sin,
			y: piece.center.y + piece.u.y * cos + piece.v.y * sin,
		};
	}
	const [p, q, r, s] = piece.points;
	const m = 1 - t;
	const a = m * m * m,
		b = 3 * m * m * t,
		c = 3 * m * t * t,
		d = t * t * t;
	return { x: a * p.x + b * q.x + c * r.x + d * s.x, y: a * p.y + b * q.y + c * r.y + d * s.y };
}

/** The part of a piece between two parameters; it runs backwards when `a` is above `b`. */
export function partOf(piece: CurvePiece, a: number, b: number): CurvePiece {
	if (piece.kind === 'line')
		return { kind: 'line', points: [pointOn(piece, a), pointOn(piece, b)] };
	if (piece.kind === 'arc') {
		const sweep = piece.to - piece.from;
		return { ...piece, from: piece.from + sweep * a, to: piece.from + sweep * b };
	}
	if (a > b) {
		const [p, q, r, s] = (partOf(piece, b, a) as typeof piece).points;
		return { kind: 'cubic', points: [s, r, q, p] };
	}
	// De Casteljau at `b`, then at `a` of what is left.
	const [p, q, r, s] = piece.points;
	const cut = (w: readonly [Point2, Point2, Point2, Point2], t: number, first: boolean) => {
		const pq = mix(w[0], w[1], t),
			qr = mix(w[1], w[2], t),
			rs = mix(w[2], w[3], t);
		const pr = mix(pq, qr, t),
			qs = mix(qr, rs, t);
		const middle = mix(pr, qs, t);
		return (first ? [w[0], pq, pr, middle] : [middle, qs, rs, w[3]]) as [
			Point2,
			Point2,
			Point2,
			Point2,
		];
	};
	const head = cut([p, q, r, s], b, true);
	return { kind: 'cubic', points: a <= 0 || b <= 0 ? head : cut(head, a / b, false) };
}

export function boxOf(piece: CurvePiece): CurveBox {
	const a = pointOn(piece, 0),
		b = pointOn(piece, 1);
	const xs = [a.x, b.x],
		ys = [a.y, b.y];
	if (piece.kind === 'cubic') {
		const [p, q, r, s] = piece.points;
		xs.push(...cubicRange(p.x, q.x, r.x, s.x));
		ys.push(...cubicRange(p.y, q.y, r.y, s.y));
	} else if (piece.kind === 'arc') {
		const low = Math.min(piece.from, piece.to),
			high = Math.max(piece.from, piece.to);
		for (const [values, angle] of [
			[xs, Math.atan2(piece.v.x, piece.u.x)],
			[ys, Math.atan2(piece.v.y, piece.u.y)],
		] as const)
			for (let turn = Math.ceil((low - angle) / Math.PI); ; turn++) {
				const at = angle + turn * Math.PI;
				if (!(at <= high)) break;
				const p = pointOn(piece, (at - piece.from) / (piece.to - piece.from));
				values.push(values === xs ? p.x : p.y);
			}
	}
	return {
		minX: Math.min(...xs),
		minY: Math.min(...ys),
		maxX: Math.max(...xs),
		maxY: Math.max(...ys),
	};
}

export const boxesMeet = (a: CurveBox, b: CurveBox, room: number) =>
	a.minX <= b.maxX + room &&
	b.minX <= a.maxX + room &&
	a.minY <= b.maxY + room &&
	b.minY <= a.maxY + room;

/** An outline of SVG path data (absolute `M L A C Z`, as our readers write it), mapped by `matrix`. */
export function curveContours(
	path: string,
	[a, b, c, d, e, f]: CurveMatrix = [1, 0, 0, 1, 0, 0],
): CurvePiece[][] {
	const map = (p: Point2): Point2 => ({ x: a * p.x + c * p.y + e, y: b * p.x + d * p.y + f });
	const turn = (p: Point2): Point2 => ({ x: a * p.x + c * p.y, y: b * p.x + d * p.y });
	const result: CurvePiece[][] = [];
	let current: CurvePiece[] = [],
		at: Point2 = { x: 0, y: 0 },
		start = at;
	const line = (to: Point2) => {
		const points = [map(at), map(to)] as const;
		if (distanceBetween(...points) > CURVE_TOLERANCE) current.push({ kind: 'line', points });
		at = to;
	};
	const arc = (n: readonly number[]) => {
		const to = { x: n[5]!, y: n[6]! };
		const found = svgArcCenter(at, n[0]!, n[1]!, n[2]!, n[3] !== 0, n[4] !== 0, to);
		if (!found) return line(to);
		const { cx, cy, rx, ry, cosPhi, sinPhi, theta1, deltaTheta } = found;
		current.push({
			kind: 'arc',
			center: map({ x: cx, y: cy }),
			u: turn({ x: rx * cosPhi, y: rx * sinPhi }),
			v: turn({ x: -ry * sinPhi, y: ry * cosPhi }),
			from: theta1,
			to: theta1 + deltaTheta,
		});
		at = to;
	};
	for (const { type, values: args } of tokenizeSvgPath(path, { strict: true })) {
		const point = (i: number): Point2 => ({ x: args[i]!, y: args[i + 1]! });
		if (type === 'M') {
			if (current.length) result.push(current);
			current = [];
			at = start = point(0);
			for (let i = 2; i + 1 < args.length; i += 2) line(point(i));
		} else if (type === 'L') for (let i = 0; i + 1 < args.length; i += 2) line(point(i));
		else if (type === 'A') for (let i = 0; i + 6 < args.length; i += 7) arc(args.slice(i, i + 7));
		else if (type === 'C')
			for (let i = 0; i + 5 < args.length; i += 6) {
				current.push({
					kind: 'cubic',
					points: [map(at), map(point(i)), map(point(i + 2)), map(point(i + 4))],
				});
				at = point(i + 4);
			}
		else if (type === 'Q')
			for (let i = 0; i + 3 < args.length; i += 4) {
				const [middle, to] = [point(i), point(i + 2)];
				// The same curve with two handles, each two thirds of the way to the one it has.
				const handle = (from: Point2): Point2 => ({
					x: from.x + ((middle.x - from.x) * 2) / 3,
					y: from.y + ((middle.y - from.y) * 2) / 3,
				});
				current.push({
					kind: 'cubic',
					points: [map(at), map(handle(at)), map(handle(to)), map(to)],
				});
				at = to;
			}
		else if (type === 'Z') line(start);
		else throw new SyntaxError(`Path command ${type} is not one of an outline.`);
	}
	if (current.length) result.push(current);
	return result;
}
