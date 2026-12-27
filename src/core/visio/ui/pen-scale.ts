import type { VisioForeignVectorCommand } from '../foreign-vector';
import type { VisioMatrix } from '../model';

/** The way a straight path runs, or `undefined` for one that turns, bends or goes nowhere. */
function direction(
	commands: readonly VisioForeignVectorCommand[],
): readonly [number, number] | undefined {
	let x = 0,
		y = 0,
		across = 0,
		down = 0;
	for (const { command, values } of commands) {
		if (command === 'Z') continue;
		const [nextX = 0, nextY = 0] = values;
		if (command !== 'M') {
			const dx = nextX - x,
				dy = nextY - y;
			if (command !== 'L' || Math.abs(dx * down - dy * across) > 1e-9) return undefined;
			if (dx || dy) [across, down] = [dx, dy];
		}
		[x, y] = [nextX, nextY];
	}
	return across || down ? [across, down] : undefined;
}

/**
 * How wide `matrix` draws a line one unit wide. A picture stretched unevenly makes its upright and
 * level lines differ: `line` is a straight path with the scale across it, and `mixed` any other
 * path with the mean scale. `even` is every path of a picture that keeps its proportions, within a
 * tenth.
 */
export function visioPenScale(
	commands: readonly VisioForeignVectorCommand[],
	[a, b, c, d]: VisioMatrix,
): { scale: number; kind: 'even' | 'line' | 'mixed' } {
	const area = Math.abs(a * d - b * c);
	const mean = Math.sqrt(area);
	// The product is the difference between the squares of the largest and the smallest scale.
	if (Math.hypot(a - d, b + c) * Math.hypot(a + d, b - c) <= area * 0.2)
		return { scale: mean, kind: 'even' };
	const [x, y] = direction(commands) ?? [0, 0];
	const length = Math.hypot(a * x + c * y, b * x + d * y);
	return length
		? { scale: (area * Math.hypot(x, y)) / length, kind: 'line' }
		: { scale: mean, kind: 'mixed' };
}
