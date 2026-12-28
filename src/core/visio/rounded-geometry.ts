export type RectanglePoint = readonly [number, number];

const CLOSED_GAP = 8e-7;
/** Shorter sides vanish in the path data. */
const SHORTEST = 1e-9;

/** What is left of a corner that a radius rounds: how far the arc reaches along both of its sides. */
interface Corner {
	reach: number;
	radius: number;
	sweep: 0 | 1;
}

/**
 * Rounding is the arc radius at contiguous path segments, in internal inches.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/rounding-cell-line-format-section
 *
 * Rounds a line of straight segments, open or closed, at any angle, with the radii Visio 16 gives it
 * (`corner-rounding-native.md`, docs/visio/dev/connector-rounding.md). An arc reaches
 * `radius * tan(turn / 2)` along both sides of its corner. Where that is too far, Visio shortens it:
 * the first segment and every outgoing one give half their length, an incoming one all that the
 * corner before it has left, and the corner that closes an outline what its neighbors have left.
 *
 * A corner on a repeated vertex stays sharp: Visio authors use one to suppress rounding. So does the
 * one where an outline ends that is only a part of its section, and in all but the first of those
 * (`part`, from 0) the first segment counts as an outgoing one.
 */
export function roundedLinePath(
	points: readonly RectanglePoint[] | undefined,
	rounding: number,
	point: (x: number, y: number) => string,
	part?: number,
): { path: string; extraCommands: number } | undefined {
	if (!points || points.length < 3 || !Number.isFinite(rounding) || rounding < 1e-9)
		return undefined;
	if (!points.every((p) => p.every(Number.isFinite))) return undefined;
	const first = points[0]!,
		last = points.at(-1)!;
	// Visio 16 still closes a gap of 7e-7 inches, and not one of 1e-6.
	const closed =
		part === undefined && Math.hypot(first[0] - last[0], first[1] - last[1]) < CLOSED_GAP;
	const directions: RectanglePoint[] = [],
		lengths: number[] = [];
	for (let i = 1; i < points.length; i++) {
		const dx = points[i]![0] - points[i - 1]![0],
			dy = points[i]![1] - points[i - 1]![1];
		// Exact for horizontal and vertical segments.
		const length = dx && dy ? Math.hypot(dx, dy) : Math.abs(dx || dy);
		if (!Number.isFinite(length)) return undefined;
		directions.push(length ? [dx / length, dy / length] : [0, 0]);
		lengths.push(length);
	}
	const segments = lengths.length;
	/** The corner after segment `from`, with the room both of its sides have for the arc. */
	const corner = (from: number, before: number, after: number): Corner | undefined => {
		const a = directions[from]!,
			b = directions[(from + 1) % segments]!;
		const cross = a[0] * b[1] - a[1] * b[0],
			along = 1 + a[0] * b[0] + a[1] * b[1];
		const wanted = (rounding * Math.abs(cross)) / along;
		// Straight on as far as it shows, straight back or on a repeated vertex: Visio leaves it sharp.
		if (Math.abs(cross) < 1e-9 || wanted < 1e-7) return undefined;
		const reach = Math.min(wanted, before, after);
		// A side that is only rounding noise is a repeated vertex too.
		if (reach < SHORTEST) return undefined;
		return {
			reach,
			radius: reach === wanted ? rounding : (reach * along) / Math.abs(cross),
			sweep: cross > 0 ? 1 : 0,
		};
	};
	const corners: (Corner | undefined)[] = [undefined];
	const reach = (i: number) => corners[i]?.reach ?? 0;
	for (let i = 1; i < segments; i++)
		corners.push(
			corner(
				i - 1,
				i === 1 && !part ? lengths[0]! / 2 : lengths[i - 1]! - reach(i - 1),
				lengths[i]! / 2,
			),
		);
	if (closed)
		corners[0] = corner(
			segments - 1,
			lengths[segments - 1]! - reach(segments - 1),
			lengths[0]! - reach(1),
		);
	const commands: string[] = [];
	let extraCommands = 0;
	/** The arc of a corner, after the line to it; false where the numbers are too small to tell. */
	const round = (i: number, { reach, radius, sweep }: Corner): boolean => {
		const vertex = points[i]!,
			incoming = directions[(i + segments - 1) % segments]!,
			outgoing = directions[i]!;
		const entry = point(vertex[0] - incoming[0] * reach, vertex[1] - incoming[1] * reach),
			exit = point(vertex[0] + outgoing[0] * reach, vertex[1] + outgoing[1] * reach),
			at = point(...vertex);
		// Refuse cancellation/serialization collapse rather than emit false arcs.
		if (reach < 1e-9 || radius < 1e-9 || entry === at || exit === at) return false;
		commands.push(`L ${entry}`, `A ${point(radius, radius)} 0 0 ${sweep} ${exit}`);
		extraCommands++;
		return true;
	};
	const start = corners[0];
	commands.push(
		start
			? `M ${point(first[0] + directions[0]![0] * start.reach, first[1] + directions[0]![1] * start.reach)}`
			: `M ${point(...first)}`,
	);
	for (let i = 1; i < segments; i++) {
		const turn = corners[i];
		if (!turn) commands.push(`L ${point(...points[i]!)}`);
		else if (!round(i, turn)) return undefined;
	}
	if (start) {
		if (!round(0, start)) return undefined;
	} else commands.push(`L ${point(...last)}`);
	if (!extraCommands) return undefined;
	if (closed) {
		commands.push('Z');
		extraCommands++;
	}
	return { path: commands.join(' '), extraCommands };
}
