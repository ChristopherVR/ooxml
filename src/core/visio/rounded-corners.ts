import { svgArcCenter, svgArcPoint } from '../geometry/svg-path-curves';

/** A point with the direction the line runs in there. */
type Place = readonly [x: number, y: number, dx: number, dy: number];

/** One line or curve of an outline. `from` and `to` are what its rounded ends leave of it, in 0 to 1. */
interface Piece {
	from: number;
	to: number;
	/** The length of a straight piece. */
	length?: number;
	/** The steps of a curve that was sampled, whose directions are not exact. */
	sampled?: boolean;
	at(t: number): Place;
	/** Its path data from `from` to `to`, without the point it starts at. */
	draw(from: number, to: number): string;
}
interface Fillet {
	radius: number;
	sweep: 0 | 1;
}
/** Lines and curves without a gap, with the corner before each, if it is rounded. */
interface Part {
	/** Path data that takes no part, such as an ellipse. */
	fixed?: string;
	x: number;
	y: number;
	pieces: Piece[];
	corners: (Fillet | undefined)[];
}
type Format = (x: number, y: number) => string;

/** Shorter tangents or radii than this vanish in the path data. */
const SHORTEST = 1e-9;
/** Visio 16 still closes an outline over a gap of 7e-7 inches, and not over one of 1e-6. */
const CLOSED_GAP = 8e-7;
/** What Visio 16 tries where a curve meets a corner, before it leaves the corner alone. */
const TRIES = [1, 1 / 2, 1 / 4];
const STEPS = 4;
const HALF = 0.5;

const unit = (x: number, y: number, dx: number, dy: number): Place => {
	const length = Math.hypot(dx, dy);
	return length > 0 ? [x, y, dx / length, dy / length] : [x, y, 0, 0];
};

function line(x0: number, y0: number, x1: number, y1: number, format: Format): Piece {
	const dx = x1 - x0,
		dy = y1 - y0;
	return {
		from: 0,
		to: 1,
		length: Math.hypot(dx, dy),
		at: (t) => unit(x0 + dx * t, y0 + dy * t, dx, dy),
		draw: (_, to) => `L ${to === 1 ? format(x1, y1) : format(x0 + dx * to, y0 + dy * to)}`,
	};
}

/** An `A` command: `values` are its numbers, the end point last. */
function arc(x0: number, y0: number, values: readonly number[], format: Format): Piece | undefined {
	const [rx, ry, turn, large, sweep, x1, y1] = values as [
		number,
		number,
		number,
		number,
		number,
		number,
		number,
	];
	const own = svgArcCenter({ x: x0, y: y0 }, rx, ry, turn, !!large, !!sweep, { x: x1, y: y1 });
	if (!own) return;
	const place = (t: number) => svgArcPoint(own, own.theta1 + own.deltaTheta * t);
	return {
		from: 0,
		to: 1,
		at(t) {
			const angle = own.theta1 + own.deltaTheta * t;
			const { x, y } = place(t);
			const a = -own.rx * Math.sin(angle) * own.deltaTheta,
				b = own.ry * Math.cos(angle) * own.deltaTheta;
			return unit(x, y, a * own.cosPhi - b * own.sinPhi, a * own.sinPhi + b * own.cosPhi);
		},
		draw(from, to) {
			const { x, y } = to === 1 ? { x: x1, y: y1 } : place(to);
			const long = Math.abs(own.deltaTheta) * (to - from) > Math.PI ? 1 : 0;
			return `A ${format(rx, ry)} ${turn} ${long} ${sweep} ${format(x, y)}`;
		},
	};
}

/** A `C` or `Q` command, by its points. */
function bezier(points: readonly (readonly [number, number])[], format: Format): Piece {
	/** The points of the part up to `t`, and those of the part from there. */
	const split = (own: typeof points, t: number) => {
		const before = [own[0]!],
			after = [own.at(-1)!];
		for (let row = own; row.length > 1;) {
			row = row
				.slice(1)
				.map(([x, y], i) => [row[i]![0] + (x - row[i]![0]) * t, row[i]![1] + (y - row[i]![1]) * t]);
			before.push(row[0]!);
			after.unshift(row.at(-1)!);
		}
		return [before, after] as const;
	};
	return {
		from: 0,
		to: 1,
		at(t) {
			const [before, after] = split(points, t);
			const [x, y] = after[0]!;
			// A control point on an end says nothing about the direction there.
			for (let i = 1; i < points.length; i++) {
				const near = before[points.length - 1 - i]!,
					far = after[i]!;
				if (Math.hypot(far[0] - near[0], far[1] - near[1]) > SHORTEST)
					return unit(x, y, far[0] - near[0], far[1] - near[1]);
			}
			return [x, y, 0, 0];
		},
		draw(from, to) {
			const upper = to === 1 ? points : split(points, to)[0];
			const own = from === 0 ? upper : split(upper, from / to)[1];
			return `${points.length > 3 ? 'C' : 'Q'} ${own
				.slice(1)
				.map((point) => format(...point))
				.join(' ')}`;
		},
	};
}

/** The steps in which the length of a Bezier is measured. */
const LENGTHS = 16;
/** A curve of several Beziers. It has no corners between them, and a share of it is one of its length. */
function chain(curves: readonly Piece[]): Piece {
	const along = [0];
	for (const curve of curves) {
		let [x, y] = curve.at(0);
		for (let i = 1; i <= LENGTHS; i++) {
			const [toX, toY] = curve.at(i / LENGTHS);
			along.push(along.at(-1)! + Math.hypot(toX - x, toY - y));
			[x, y] = [toX, toY];
		}
	}
	/** The Bezier at a share, and how far along it. */
	const place = (share: number): [curve: number, t: number] => {
		if (share === 1) return [curves.length - 1, 1];
		const distance = share * along.at(-1)!;
		const step = stepAt(along, distance);
		const rest = (distance - along[step]!) / (along[step + 1]! - along[step]! || 1);
		return [Math.floor(step / LENGTHS), ((step % LENGTHS) + rest) / LENGTHS];
	};
	return {
		from: 0,
		to: 1,
		at(share) {
			const [curve, t] = place(share);
			return curves[curve]!.at(t);
		},
		draw(from, to) {
			const [first, start] = place(from),
				[last, end] = place(to);
			return curves
				.slice(first, last + 1)
				.map((curve, i) => curve.draw(i ? 0 : start, first + i === last ? end : 1))
				.join(' ');
		},
	};
}

/** The step of `along`, the growing lengths up to each point, that `distance` falls in. */
function stepAt(along: readonly number[], distance: number): number {
	let low = 0,
		high = along.length - 2;
	while (low < high) {
		const middle = (low + high + 1) >> 1;
		if (along[middle]! <= distance) low = middle;
		else high = middle - 1;
	}
	return low;
}

/** A curve that was sampled as a row of points. */
function sampled(points: readonly (readonly [number, number])[], format: Format): Piece {
	const along = [0];
	for (let i = 1; i < points.length; i++)
		along.push(
			along[i - 1]! +
				Math.hypot(points[i]![0] - points[i - 1]![0], points[i]![1] - points[i - 1]![1]),
		);
	const length = along.at(-1)!;
	const step = (distance: number) => stepAt(along, distance);
	const direction = (i: number) => {
		const [x, y] = points[Math.max(0, i)]!,
			[toX, toY] = points[Math.min(points.length - 1, i + 1)]!;
		return unit(0, 0, toX - x, toY - y);
	};
	const place = (distance: number) => {
		const i = step(distance);
		const [x, y] = points[i]!,
			[toX, toY] = points[i + 1]!;
		const t = (distance - along[i]!) / (along[i + 1]! - along[i]! || 1);
		return { i, t, x: x + (toX - x) * t, y: y + (toY - y) * t };
	};
	return {
		from: 0,
		to: 1,
		sampled: true,
		at(share) {
			const { i, t, x, y } = place(share * length);
			// It turns from the middle of a step to the middle of the next.
			const other = t < 0.5 ? i - 1 : i + 1;
			const own = direction(i);
			if (other < 0 || other > points.length - 2) return [x, y, own[2], own[3]];
			const next = direction(other),
				weight = Math.abs(t - 0.5);
			return unit(
				x,
				y,
				own[2] * (1 - weight) + next[2] * weight,
				own[3] * (1 - weight) + next[3] * weight,
			);
		},
		draw(from, to) {
			const start = from * length,
				end = to * length;
			const first = from === 0 ? 1 : step(start) + 1,
				last = to === 1 ? points.length : step(end) + 1;
			const own = points.slice(first, last).map((point) => `L ${format(...point)}`);
			if (to !== 1 || !own.length) {
				const { x, y } = place(end);
				own.push(`L ${format(x, y)}`);
			}
			return own.join(' ');
		},
	};
}

/**
 * How far along two pieces the circle of `radius` touches them on the side `side` (1 left, -1 right) of
 * the corner they form, or undefined where there is none within `low` of the first and `high` of the next.
 */
function touches(
	before: Piece,
	after: Piece,
	radius: number,
	side: number,
	low: number,
	high: number,
): [u: number, v: number] | undefined {
	const gap = (u: number, v: number, r: number): [number, number] => {
		const [x, y, dx, dy] = before.at(u),
			[toX, toY, toDx, toDy] = after.at(v);
		return [x - toX - side * r * (dy - toDy), y - toY + side * r * (dx - toDx)];
	};
	let u = 1,
		v = 0,
		du = 0,
		dv = 0;
	const near = 1e-6;
	// The circle grows in a few steps, and each finds its place from the one before.
	for (let step = 1; step <= STEPS; step++) {
		const r = (radius * step) / STEPS,
			[startU, startV] = [u, v];
		u += du;
		v += dv;
		for (let turn = 0; ; turn++) {
			const [x, y] = gap(u, v, r);
			if (Math.hypot(x, y) < 1e-9 * Math.max(1, radius)) break;
			if (turn > 11) return;
			const [ux, uy] = gap(u - near, v, r),
				[vx, vy] = gap(u, v + near, r);
			const a = (x - ux) / near,
				b = (vx - x) / near,
				c = (y - uy) / near,
				d = (vy - y) / near;
			const determinant = a * d - b * c;
			if (!(Math.abs(determinant) > 1e-12)) return;
			u -= (d * x - b * y) / determinant;
			v -= (a * y - c * x) / determinant;
			if (!(u > -1 && u < 2 && v > -1 && v < 2)) return;
		}
		// A curve reaches its middle from its end, but not from its start.
		if (u < low - 1e-6 || (high === HALF ? v > high - 1e-7 : v > high + 1e-6) || u > 1 || v < 0)
			return;
		du = u - startU;
		dv = v - startV;
	}
	return [Math.max(low, u), Math.min(high, v)];
}

/**
 * Rounds the corner between two pieces as Visio 16 does, and shortens both for it. `low` and `high` are
 * how far it may reach into them.
 */
function fillet(
	before: Piece,
	after: Piece,
	rounding: number,
	low: number,
	high: number,
): Fillet | undefined {
	const [, , dx, dy] = before.at(1),
		[, , toDx, toDy] = after.at(0);
	const cross = dx * toDy - dy * toDx,
		dot = dx * toDx + dy * toDy;
	const straight = before.length !== undefined && after.length !== undefined;
	if (!(Math.abs(cross) > (before.sampled || after.sampled ? 5e-3 : straight ? 1e-9 : 1e-5)))
		return;
	const sweep = cross > 0 ? 1 : 0;
	if (straight) {
		// Between lines the radius shrinks until its tangents fit.
		const tangent = Math.abs(cross) / (1 + dot);
		const reach = Math.min(rounding * tangent, (1 - low) * before.length!, high * after.length!);
		const radius = reach / tangent;
		if (!(reach >= SHORTEST && radius >= SHORTEST && Number.isFinite(radius))) return;
		before.to = 1 - reach / before.length!;
		after.from = reach / after.length!;
		return { radius, sweep };
	}
	for (const share of TRIES) {
		const radius = rounding * share;
		if (radius < SHORTEST) return;
		const found = touches(before, after, radius, sweep ? 1 : -1, low, high);
		if (!found) continue;
		[before.to, after.from] = found;
		return { radius, sweep };
	}
	return;
}

/** The parts of a section, or undefined for numbers that cannot be computed with. */
function readParts(
	commands: readonly string[],
	curves: ReadonlySet<number>,
	format: Format,
): Part[] | undefined {
	const parts: Part[] = [];
	let x = 0,
		y = 0,
		part: Part | undefined;
	for (const [index, text] of commands.entries()) {
		const tokens = text.split(' ');
		const numbers = tokens.filter((token) => !/^[A-Z]$/.test(token)).map(Number);
		if (!numbers.every((value) => Math.abs(value) <= 1e9)) return;
		const letter = tokens[0]!;
		const [endX, endY] = [numbers.at(-2)!, numbers.at(-1)!];
		if (text.endsWith('Z')) {
			// An ellipse, or a curve that closes itself.
			parts.push({ fixed: text, x: 0, y: 0, pieces: [], corners: [] });
			part = undefined;
			// It goes on from where it starts.
			[x, y] = numbers as [number, number];
			continue;
		}
		if (letter === 'M' || !part) {
			part = {
				x: letter === 'M' ? endX : x,
				y: letter === 'M' ? endY : y,
				pieces: [],
				corners: [],
			};
			if (letter !== 'M') part.fixed = '';
			parts.push(part);
			[x, y] = [part.x, part.y];
			if (letter === 'M') continue;
		}
		const points: [number, number][] = [[x, y]];
		if (letter !== 'A')
			for (let i = 0; i < numbers.length; i += 2) points.push([numbers[i]!, numbers[i + 1]!]);
		if (letter === 'A') {
			const own = arc(x, y, numbers, format);
			if (own) part.pieces.push(own);
		} else if ((letter === 'C' || letter === 'Q') && curves.has(index)) {
			const beziers: Piece[] = [];
			const degree = letter === 'C' ? 3 : 2;
			for (let i = 0; i + degree < points.length; i += degree)
				beziers.push(bezier(points.slice(i, i + degree + 1), format));
			part.pieces.push(chain(beziers));
		} else if (letter === 'C' || letter === 'Q') part.pieces.push(bezier(points, format));
		else if (curves.has(index)) part.pieces.push(sampled(points, format));
		else
			for (let i = 1; i < points.length; i++)
				part.pieces.push(line(...points[i - 1]!, ...points[i]!, format));
		[x, y] = [endX, endY];
	}
	return parts;
}

/**
 * The outline of a section with its corners rounded as Visio 16 rounds them
 * (`__fixtures__/outlines-native.md`), and how many commands that adds.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/rounding-cell-line-format-section
 *
 * Every corner within a part is rounded. The one where a part starts is only rounded where the last row of
 * the whole section ends on its first point. Corners are taken in order. Each piece gives the corner at its
 * start at most half of its length and the one at its end what is left, the very first piece half as well.
 *
 * `curves` tells which commands are one curve: its Beziers, or its points where it was sampled.
 */
export function roundCorners(
	commands: readonly string[],
	rounding: number,
	format: Format,
	curves: ReadonlySet<number>,
): { path: string; added: number } | undefined {
	const parts =
		rounding >= SHORTEST && rounding <= 1e9 ? readParts(commands, curves, format) : undefined;
	if (!parts) return;
	let added = 0;
	const first = parts[0]!,
		last = parts.at(-1)!;
	for (const { pieces, corners } of parts)
		for (let i = 1; i < pieces.length; i++) {
			const before = pieces[i - 1]!;
			corners[i] = fillet(
				before,
				pieces[i]!,
				rounding,
				before === first.pieces[0] ? HALF : before.from,
				HALF,
			);
			if (corners[i]) added++;
		}
	const opening = first.pieces[0],
		closing = last.pieces.at(-1);
	if (opening && closing && opening !== closing && first.fixed === undefined) {
		const [x, y] = closing.at(1);
		if (Math.hypot(x - first.x, y - first.y) < CLOSED_GAP)
			first.corners[0] = fillet(closing, opening, rounding, closing.from, opening.to);
	}
	const start = first.corners[0];
	if (start) added += first === last ? 2 : 1;
	if (!added) return { path: commands.join(' '), added };
	const path: string[] = [];
	const curve = ({ radius, sweep }: Fillet, next: Piece) => {
		const [x, y] = next.at(next.from);
		return `A ${format(radius, radius)} 0 0 ${sweep} ${format(x, y)}`;
	};
	for (const { fixed, x, y, pieces, corners } of parts) {
		if (fixed !== undefined) path.push(...(fixed ? [fixed] : []));
		else if (corners[0]) {
			const [startX, startY] = pieces[0]!.at(pieces[0]!.from);
			path.push(`M ${format(startX, startY)}`);
		} else path.push(`M ${format(x, y)}`);
		for (const [i, piece] of pieces.entries()) {
			const corner = i ? corners[i] : undefined;
			if (corner) path.push(curve(corner, piece));
			path.push(piece.draw(piece.from, piece.to));
		}
	}
	if (start) path.push(curve(start, opening!));
	if (start && first === last) path.push('Z');
	return { path: path.join(' '), added };
}
