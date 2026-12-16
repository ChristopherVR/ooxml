/**
 * Open SVG paths as line and cubic pieces that can be cut where they cross a circle around one
 * of their ends: the geometry an arrowhead setback needs on a routed or curved line. DOM-free and
 * format-neutral; the product decides the radius and which end rule applies.
 *
 * @module geometry/open-path
 */

import { parsePath } from './absolute-svg-path';

type Xy = readonly [number, number];

/** One drawing piece of an open path, from `from` to `to`; `move` starts a new subpath. */
export interface OpenPathPiece {
	from: Xy;
	to: Xy;
	/** Cubic control points; absent for a straight piece. */
	controls?: readonly [Xy, Xy];
	/** True when a move-to precedes this piece (a gap such as a line jump). */
	move: boolean;
}

/** A point on a piece: `t` is the piece parameter in [0, 1]. */
export interface OpenPathLocation {
	piece: number;
	t: number;
	point: Xy;
}

const SAMPLES = 64;

/** Absolute pieces of an open path, or `undefined` for a closed, empty or malformed path. */
export function openPathPieces(d: string): OpenPathPiece[] | undefined {
	const segments = parsePath(d);
	if (!segments || segments[0]?.t !== 'M') return undefined;
	const pieces: OpenPathPiece[] = [];
	let cursor: Xy = [segments[0].x, segments[0].y];
	let move = true;
	for (const segment of segments.slice(1)) {
		if (segment.t === 'Z') return undefined;
		if (segment.t === 'M') {
			cursor = [segment.x, segment.y];
			move = true;
			continue;
		}
		const to: Xy = [segment.x, segment.y];
		const piece: OpenPathPiece =
			segment.t === 'C'
				? {
						from: cursor,
						to,
						controls: [
							[segment.x1, segment.y1],
							[segment.x2, segment.y2],
						],
						move,
					}
				: { from: cursor, to, move };
		pieces.push(piece);
		cursor = to;
		move = false;
	}
	const finite = pieces.every((p) =>
		[p.from, p.to, ...(p.controls ?? [])].every(([x, y]) => Number.isFinite(x + y)),
	);
	return pieces.length && finite ? pieces : undefined;
}

/** The point at parameter `t` of a piece. */
export function openPathPoint(piece: OpenPathPiece, t: number): Xy {
	const [x0, y0] = piece.from,
		[x3, y3] = piece.to;
	if (!piece.controls) return [x0 + (x3 - x0) * t, y0 + (y3 - y0) * t];
	const [[x1, y1], [x2, y2]] = piece.controls;
	const u = 1 - t;
	const a = u * u * u,
		b = 3 * u * u * t,
		c = 3 * u * t * t,
		e = t * t * t;
	return [a * x0 + b * x1 + c * x2 + e * x3, a * y0 + b * y1 + c * y2 + e * y3];
}

/** Straight length of a piece's chord (exact for a straight piece). */
export function openPathChord(piece: OpenPathPiece): number {
	return Math.hypot(piece.to[0] - piece.from[0], piece.to[1] - piece.from[1]);
}

const distance = (a: Xy, b: Xy) => Math.hypot(a[0] - b[0], a[1] - b[1]);

/**
 * Where the path, walked from one end, first reaches the circle of `radius` around that end.
 * The walk stays in the end's subpath and visits at most `limit` pieces. Returns `inside` when
 * that stretch never leaves the circle.
 */
export function openPathCircleCrossing(
	pieces: readonly OpenPathPiece[],
	side: 'start' | 'end',
	radius: number,
	limit = Infinity,
): OpenPathLocation | 'inside' {
	const forward = side === 'start';
	const center = forward ? pieces[0]!.from : pieces[pieces.length - 1]!.to;
	for (let step = 0; step < pieces.length && step < limit; step++) {
		const index = forward ? step : pieces.length - 1 - step;
		const piece = pieces[index]!;
		// Moving away from the end: `near` is the parameter at the end's side of the piece.
		const near = forward ? 0 : 1;
		const at = (s: number) => distance(openPathPoint(piece, s), center) - radius;
		let previous = near;
		for (let sample = 1; sample <= SAMPLES; sample++) {
			const s = forward ? sample / SAMPLES : 1 - sample / SAMPLES;
			if (at(s) < 0) {
				previous = s;
				continue;
			}
			// The crossing lies between `previous` (inside) and `s` (outside or on the circle).
			let inside = previous,
				outside = s;
			for (let i = 0; i < 60 && Math.abs(outside - inside) > 1e-15; i++) {
				const middle = (inside + outside) / 2;
				if (at(middle) < 0) inside = middle;
				else outside = middle;
			}
			return { piece: index, t: outside, point: openPathPoint(piece, outside) };
		}
		if (forward ? pieces[index + 1]?.move : piece.move) break;
	}
	return 'inside';
}

/** Split a cubic piece and keep the parameter range [t0, t1]. */
function slice(piece: OpenPathPiece, t0: number, t1: number, move: boolean): OpenPathPiece {
	const from = openPathPoint(piece, t0),
		to = openPathPoint(piece, t1);
	if (!piece.controls) return { from, to, move };
	// Derivative scaled to the sub-interval gives the new control points.
	const [[x1, y1], [x2, y2]] = piece.controls;
	const [x0, y0] = piece.from,
		[x3, y3] = piece.to;
	const derivative = (t: number): Xy => {
		const u = 1 - t;
		return [
			3 * (u * u * (x1 - x0) + 2 * u * t * (x2 - x1) + t * t * (x3 - x2)),
			3 * (u * u * (y1 - y0) + 2 * u * t * (y2 - y1) + t * t * (y3 - y2)),
		];
	};
	const scale = (t1 - t0) / 3;
	const d0 = derivative(t0),
		d1 = derivative(t1);
	return {
		from,
		to,
		controls: [
			[from[0] + d0[0] * scale, from[1] + d0[1] * scale],
			[to[0] - d1[0] * scale, to[1] - d1[1] * scale],
		],
		move,
	};
}

/** The pieces between two locations (either end may be left whole). */
export function openPathBetween(
	pieces: readonly OpenPathPiece[],
	start: OpenPathLocation | undefined,
	end: OpenPathLocation | undefined,
): OpenPathPiece[] {
	const first = start?.piece ?? 0,
		last = end?.piece ?? pieces.length - 1;
	const out: OpenPathPiece[] = [];
	for (let index = first; index <= last; index++) {
		const piece = pieces[index]!;
		const t0 = index === first && start ? start.t : 0,
			t1 = index === last && end ? end.t : 1;
		out.push(t0 === 0 && t1 === 1 ? piece : slice(piece, t0, t1, piece.move || index === first));
	}
	if (out[0]) out[0] = { ...out[0], move: true };
	return out;
}

const text = (n: number) => {
	const rounded = Math.round(n * 1e9) / 1e9;
	return String(rounded === 0 ? 0 : rounded);
};
const pair = ([x, y]: Xy) => `${text(x)} ${text(y)}`;

/** Path data for pieces, with a move-to wherever a subpath starts. */
export function openPathData(pieces: readonly OpenPathPiece[]): string {
	return pieces
		.map((piece) => {
			const head = piece.move ? `M ${pair(piece.from)} ` : '';
			return piece.controls
				? `${head}C ${pair(piece.controls[0])} ${pair(piece.controls[1])} ${pair(piece.to)}`
				: `${head}L ${pair(piece.to)}`;
		})
		.join(' ');
}

interface SourceCommand {
	text: string;
	/** Index of the command's first piece (for a bare move-to, of the next piece). */
	first: number;
	count: number;
	move: boolean;
}

/** The source commands of a path with the pieces each one draws, or undefined when unsure. */
function sourceCommands(d: string, total: number): SourceCommand[] | undefined {
	const commands: SourceCommand[] = [];
	let first = 0;
	for (const text of d.match(/[MLHVCSQTAZmlhvcsqtaz][^MLHVCSQTAZmlhvcsqtaz]*/g) ?? []) {
		const move = /^m/i.test(text);
		// Counting needs no true current point, so a relative command is read from the origin.
		const segments = parsePath(move ? text : `M 0 0 ${text}`);
		if (!segments) return undefined;
		const count = segments.filter((segment) => segment.t !== 'M' && segment.t !== 'Z').length;
		commands.push({ text: text.trim(), first, count, move });
		first += count;
	}
	return first === total ? commands : undefined;
}

/**
 * Path data for the stretch between two locations that copies every source command it keeps
 * whole (arcs stay arcs) and rewrites only the commands a location cuts. Falls back to
 * {@link openPathData} when the source cannot be mapped to its pieces.
 */
export function openPathTrimmed(
	d: string,
	pieces: readonly OpenPathPiece[],
	start: OpenPathLocation | undefined,
	end: OpenPathLocation | undefined,
): string {
	if (!start && !end) return d;
	const commands = sourceCommands(d, pieces.length);
	if (!commands) return openPathData(openPathBetween(pieces, start, end));
	const s = start?.piece ?? 0,
		e = end?.piece ?? pieces.length - 1;
	const out = [`M ${pair(start ? start.point : pieces[0]!.from)}`];
	for (const command of commands) {
		const last = command.first + command.count - 1;
		if (command.count === 0) {
			if (command.move && command.first > s && command.first <= e) out.push(command.text);
			continue;
		}
		if (last < s || command.first > e) continue;
		const whole =
			(command.first > s || (command.first === s && !start && !command.move)) &&
			(last < e || (last === e && !end));
		if (whole) {
			out.push(command.text);
			continue;
		}
		const from = Math.max(command.first, s),
			to = Math.min(last, e);
		const sliced = openPathBetween(
			pieces.slice(from, to + 1),
			from === s && start ? { ...start, piece: 0 } : undefined,
			to === e && end ? { ...end, piece: to - from } : undefined,
		);
		// The first sliced piece follows the point already written unless a move-to starts it.
		const moved = command.move && command.first > s;
		out.push(openPathData(sliced).replace(/^M \S+ \S+ /, moved ? '$&' : ''));
	}
	return out.join(' ');
}
