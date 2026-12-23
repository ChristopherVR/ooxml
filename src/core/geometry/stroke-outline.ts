/**
 * The outline of a stroked line as polygons to be filled together with the non-zero rule: a
 * rectangle for every straight piece, a wedge, mitre or disc for every join and cap. Dashes are cut
 * first. DOM-free.
 */

type Point = readonly [x: number, y: number];

export interface StrokeStyle {
	width: number;
	/** PDF's numbers: 0 butt, 1 round, 2 projecting square. */
	cap: number;
	/** PDF's numbers: 0 mitre, 1 round, 2 bevel. */
	join: number;
	/** The longest mitre, as a multiple of the width. */
	miterLimit: number;
	/** Lengths on and off in turn; empty for a solid line. */
	dash: readonly number[];
	dashPhase: number;
}

export interface Polyline {
	readonly points: readonly Point[];
	readonly closed: boolean;
}

/** The corners one outline may have in all, whatever its caps and joins. */
const MAX_CORNERS = 200_000;
/** The dashes one line may be cut into. */
const MAX_DASHES = 20_000;
/** A turn this slight (radians), as between the pieces of a flattened curve, needs no round join. */
const SLIGHT_TURN = 0.2;

const distance = (a: Point, b: Point) => Math.hypot(b[0] - a[0], b[1] - a[1]);

/** The line without repeated points; a closed one does not repeat its first point at the end. */
function distinct({ points, closed }: Polyline): Polyline {
	const kept = points.filter((point, index) => !index || distance(point, points[index - 1]!) > 0);
	while (closed && kept.length > 1 && distance(kept[0]!, kept.at(-1)!) === 0) kept.pop();
	return { points: kept, closed };
}

/** The dashes of a line as lines of their own; undefined when there are too many. */
function dashed(line: Polyline, dash: readonly number[], phase: number): Polyline[] | undefined {
	const pattern = dash.length % 2 ? [...dash, ...dash] : [...dash];
	const period = pattern.reduce((sum, value) => sum + value, 0);
	if (!(period > 0)) return [line];
	const points = line.closed ? [...line.points, line.points[0]!] : line.points;
	const total = points.slice(1).reduce((sum, point, at) => sum + distance(points[at]!, point), 0);
	if ((total / period) * pattern.length > MAX_DASHES) return undefined;
	let index = 0;
	let left = ((phase % period) + period) % period;
	while (left > 0 && left >= pattern[index]!) {
		left -= pattern[index]!;
		index = (index + 1) % pattern.length;
	}
	left = pattern[index]! - left;
	const startsOn = index % 2 === 0;
	const out: Point[][] = [];
	let current: Point[] | undefined = startsOn ? [points[0]!] : undefined;
	for (let at = 1; at < points.length; at++) {
		const [a, b] = [points[at - 1]!, points[at]!];
		const length = distance(a, b);
		let done = 0;
		while (length - done > left) {
			done += left;
			const point: Point = [
				a[0] + ((b[0] - a[0]) * done) / length,
				a[1] + ((b[1] - a[1]) * done) / length,
			];
			if (current) {
				current.push(point);
				out.push(current);
				current = undefined;
			} else current = [point];
			index = (index + 1) % pattern.length;
			left = pattern[index]!;
			// A dash of no length is a dot with round or square caps.
			if (!left && out.length > MAX_DASHES) return undefined;
		}
		left -= length - done;
		current?.push(b);
	}
	if (current) {
		// A closed line whose first dash runs on from its last has no caps where it closes.
		if (line.closed && startsOn && out.length) out[0] = [...current, ...out[0]!.slice(1)];
		else out.push(current);
	}
	return out.map((dashPoints) => ({ points: dashPoints, closed: false }));
}

/**
 * The polygons of `lines` stroked with `style`, each running the same way round. Discs are drawn
 * within `tolerance` of a circle. Undefined for a line of too many dashes or corners.
 */
export function strokeOutline(
	lines: readonly Polyline[],
	style: StrokeStyle,
	tolerance: number,
): Point[][] | undefined {
	const half = style.width / 2;
	const out: Point[][] = [];
	let corners = 0;
	const add = (polygon: Point[]) => {
		if ((corners += polygon.length) > MAX_CORNERS) return;
		let area = 0;
		for (const [index, [ax, ay]] of polygon.entries()) {
			const [bx, by] = polygon[(index + 1) % polygon.length]!;
			area += ax * by - bx * ay;
		}
		out.push(area < 0 ? polygon.reverse() : polygon);
	};
	const sides = Math.min(
		128,
		Math.max(8, Math.ceil(Math.PI / Math.acos(Math.max(0, 1 - tolerance / half)) || 8)),
	);
	const disc = ([x, y]: Point) =>
		add(
			Array.from({ length: sides }, (_, index): Point => {
				const angle = (2 * Math.PI * index) / sides;
				return [x + half * Math.cos(angle), y + half * Math.sin(angle)];
			}),
		);
	const join = (at: Point, before: Point, after: Point) => {
		const cross = before[0] * after[1] - before[1] * after[0];
		const dot = before[0] * after[0] + before[1] * after[1];
		const turn = Math.abs(Math.atan2(cross, dot));
		if (turn < 1e-6) return;
		if (style.join === 1 && turn > SLIGHT_TURN) return disc(at);
		// The gap is on the outer side of the turn.
		const outer = cross > 0 ? 1 : -1;
		const from: Point = [at[0] + outer * half * before[1], at[1] - outer * half * before[0]];
		const to: Point = [at[0] + outer * half * after[1], at[1] - outer * half * after[0]];
		const ratio = 1 / Math.cos(turn / 2);
		if (style.join !== 0 || !(ratio <= Math.max(1, style.miterLimit)) || turn > Math.PI - 1e-6)
			return add([at, from, to]);
		const middle: Point = [(from[0] + to[0]) / 2 - at[0], (from[1] + to[1]) / 2 - at[1]];
		const scale = ratio * ratio;
		add([at, from, [at[0] + middle[0] * scale, at[1] + middle[1] * scale], to]);
	};
	for (const line of lines) {
		if (corners > MAX_CORNERS) return undefined;
		if (line.points.length < 2) continue;
		const pieces = style.dash.length ? dashed(line, style.dash, style.dashPhase) : [line];
		if (!pieces) return undefined;
		for (const piece of pieces) {
			const { points, closed } = distinct(piece);
			const [first] = points;
			if (!first) continue;
			if (points.length === 1) {
				// A line of no length shows only as its caps.
				if (style.cap === 1) disc(first);
				else if (style.cap === 2) {
					const [x, y] = first;
					add([
						[x - half, y - half],
						[x + half, y - half],
						[x + half, y + half],
						[x - half, y + half],
					]);
				}
				continue;
			}
			const count = closed ? points.length : points.length - 1;
			const directions = Array.from({ length: count }, (_, index): Point => {
				const [a, b] = [points[index]!, points[(index + 1) % points.length]!];
				const length = distance(a, b);
				return [(b[0] - a[0]) / length, (b[1] - a[1]) / length];
			});
			for (const [index, [dx, dy]] of directions.entries()) {
				const [a, b] = [points[index]!, points[(index + 1) % points.length]!];
				const square = !closed && style.cap === 2 ? half : 0;
				const start = index === 0 ? square : 0;
				const end = index === count - 1 ? square : 0;
				const [ax, ay] = [a[0] - dx * start, a[1] - dy * start];
				const [bx, by] = [b[0] + dx * end, b[1] + dy * end];
				const [nx, ny] = [-dy * half, dx * half];
				add([
					[ax + nx, ay + ny],
					[bx + nx, by + ny],
					[bx - nx, by - ny],
					[ax - nx, ay - ny],
				]);
				const next = directions[index + 1] ?? (closed ? directions[0] : undefined);
				if (next) join(b, [dx, dy], next);
			}
			if (!closed && style.cap === 1) {
				disc(first);
				disc(points.at(-1)!);
			}
		}
	}
	return corners > MAX_CORNERS ? undefined : out;
}
