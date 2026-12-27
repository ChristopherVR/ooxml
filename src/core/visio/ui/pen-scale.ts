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

/** What lines are drawn for. */
export interface VisioLineContext {
	/** An exported or printed page, which keeps the saved widths. */
	static: boolean;
	interactive: boolean;
	/** The width of a pixel in inches, for a page that becomes a picture. */
	hairline?: number | undefined;
}
export interface VisioThinLine {
	/** For the `stroke-width` attribute. */
	width: number;
	/** CSS that keeps the line a pixel wide on the screen at every zoom, or nothing. */
	style: string;
}

/**
 * Visio draws no line thinner than a pixel, whatever its weight. On screen the canvas says how wide
 * that is (`--vv-hairline`), and a picture has its own pixels. `scale` is how wide a line of one
 * unit comes out in inches. `measured` widens the line on the screen instead of in its own units,
 * which a picture stretched unevenly needs.
 */
export function visioThinLine(
	width: number,
	context: VisioLineContext,
	scale = 1,
	measured = false,
): VisioThinLine {
	if (!(scale > 0)) return { width, style: '' };
	let style = '';
	if (!context.static)
		style =
			measured && context.interactive
				? `vector-effect: non-scaling-stroke; stroke-width: max(1px, ${width * scale}px / var(--vv-hairline, 1))`
				: `stroke-width: max(${width}, var(--vv-hairline, 0)${scale === 1 ? '' : ` / ${scale}`})`;
	return { width: Math.max(width, (context.hairline ?? 0) / scale), style };
}

/** The same for a line of a metafile picture that `matrix` places on the page, in inches. */
export function visioForeignLine(
	commands: readonly VisioForeignVectorCommand[],
	matrix: VisioMatrix,
	width: number,
	context: VisioLineContext,
): VisioThinLine {
	const { scale, kind } = visioPenScale(commands, matrix);
	// A wide pen of an uneven picture stays an ellipse; under a pixel at 100% that does not show.
	const measured = kind === 'line' || (kind === 'mixed' && width * scale * 96 < 1);
	return visioThinLine(width, context, scale, measured);
}
