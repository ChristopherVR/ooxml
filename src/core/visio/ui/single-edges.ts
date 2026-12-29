/** Edges closer than this, in inches, and turned by less, in radians, lie on each other. */
const TOLERANCE = 1e-6;

interface Edge {
	/** The direction of its line, from 0 to a half turn, and how far the line is from the origin. */
	angle: number;
	offset: number;
	/** Where it starts and ends along that line. */
	low: number;
	high: number;
}

/** Splits a sorted list where a value is further than the tolerance from the first of its group. */
function groups<T>(sorted: readonly T[], value: (item: T) => number): T[][] {
	const result: T[][] = [];
	for (const item of sorted) {
		const group = result.at(-1);
		if (group && value(item) - value(group[0]!) <= TOLERANCE) group.push(item);
		else result.push([item]);
	}
	return result;
}

/**
 * The edges of a filled outline without those that lie on each other in pairs, which have the same on both
 * sides: Visio 16 gives them no glow (`outlines-native.md`). Undefined where there are none. The path has
 * absolute commands, and its parts are closed. Curves are kept as they are.
 */
export function singleEdges(path: string): string | undefined {
	const edges: Edge[] = [],
		curves: string[] = [];
	let x = 0,
		y = 0,
		startX = 0,
		startY = 0;
	const edge = (toX: number, toY: number) => {
		const [dx, dy] = [toX - x, toY - y];
		if (Math.hypot(dx, dy) > TOLERANCE) {
			let angle = Math.atan2(dy, dx);
			if (angle < 0) angle += Math.PI;
			// A half turn is no turn.
			if (angle > Math.PI - TOLERANCE / 2) angle = 0;
			edges.push({ angle, ...along(angle, x, y, toX, toY) });
		}
		[x, y] = [toX, toY];
	};
	for (const [text, letter = '', rest = ''] of path.matchAll(/([A-Za-z])([^A-Za-z]*)/g)) {
		// Another letter is a relative command, or the exponent of a number.
		if (!'MLACQZ'.includes(letter)) return;
		const numbers = rest
			.trim()
			.split(/[\s,]+/)
			.map(Number);
		const [toX, toY] = [numbers.at(-2)!, numbers.at(-1)!];
		if (letter === 'M') [x, y] = [startX, startY] = [toX, toY];
		else if (letter === 'L') edge(toX, toY);
		else if (letter === 'Z') edge(startX, startY);
		else {
			curves.push(`M ${x} ${y} ${text.trim()}`);
			[x, y] = [toX, toY];
		}
	}
	const result: string[] = [];
	let doubled = false;
	for (const turned of groups(
		edges.sort((a, b) => a.angle - b.angle),
		({ angle }) => angle,
	))
		for (const line of groups(
			turned.sort((a, b) => a.offset - b.offset),
			({ offset }) => offset,
		)) {
			const { angle, offset } = line[0]!;
			const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
			const ends = line.flatMap(({ low, high }) => [low, high]).sort((a, b) => a - b);
			// Where an odd number of edges lie on each other, one end of them has been passed more.
			const starts = line.map(({ low }) => low).sort((a, b) => a - b),
				stops = line.map(({ high }) => high).sort((a, b) => a - b);
			let started = 0,
				stopped = 0;
			for (let i = 0; i + 1 < ends.length; i++) {
				const [low, high] = [ends[i]!, ends[i + 1]!];
				if (high - low <= TOLERANCE) continue;
				while (started < starts.length && starts[started]! <= low + TOLERANCE) started++;
				while (stopped < stops.length && stops[stopped]! <= low + TOLERANCE) stopped++;
				if (started - stopped > 1) doubled = true;
				if ((started - stopped) % 2)
					result.push(
						`M ${low * cos - offset * sin} ${low * sin + offset * cos} L ${high * cos - offset * sin} ${high * sin + offset * cos}`,
					);
			}
		}
	return doubled ? [...result, ...curves].join(' ') : undefined;
}

/** Where a line lies, and where on it two points are. */
function along(angle: number, x: number, y: number, toX: number, toY: number) {
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	const [a, b] = [x * cos + y * sin, toX * cos + toY * sin];
	return { offset: y * cos - x * sin, low: Math.min(a, b), high: Math.max(a, b) };
}
