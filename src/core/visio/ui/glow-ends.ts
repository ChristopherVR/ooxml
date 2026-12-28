import { visioArrowPlacement } from '../arrow-path';
import { dashedPath } from './dashed-path';
import { MAX_CUTS } from './effect-budget';

/** What is read of an SVG path. */
export type LineAttributes = Pick<Element, 'getAttribute'>;

/** The dashes of an SVG path, if it has any. */
export const dashesOf = (path: LineAttributes): number[] | undefined =>
	path
		.getAttribute('stroke-dasharray')
		?.split(/[\s,]+/)
		.map(Number);

/** What of a line with flat or square ends a glow widens, each part by itself. */
export interface BluntLine {
	/** The line, or its dashes. */
	line: string;
	/** The edges across its ends, and the half squares that extended caps add before those. */
	edges: string;
	squares: string;
}

/** The ends of every open part of a path, where a glow keeps their corners as Visio 16 does. */
export function bluntLineEnds(
	d: string,
	width: number,
	beyond: number,
	dash?: readonly number[],
	phase?: number,
): BluntLine {
	// Too many dashes to cut are drawn as the whole line.
	const line = (dash && dashedPath(d, dash, phase)) || d;
	const edges: string[] = [],
		squares: string[] = [];
	for (const [part] of line.matchAll(/M[^M]*/g))
		for (const side of ['start', 'end'] as const) {
			const place = visioArrowPlacement(part, side, beyond);
			if (!place) continue;
			const [x, y, , , right, top] = place;
			const across = [(-y * width) / 2, (x * width) / 2] as const;
			edges.push(
				`M ${right - across[0]} ${top - across[1]} L ${right + across[0]} ${top + across[1]}`,
			);
			if (beyond) squares.push(`M ${right - x * beyond} ${top - y * beyond} L ${right} ${top}`);
		}
	return { line, edges: edges.join(' '), squares: squares.join(' ') };
}

/**
 * The lines, `width` wide or as thin as the glow itself, that are widened for the glow of a path, and
 * how they are drawn: flat and square ends are apart. Once too much was cut they are round.
 */
export function glowLines(
	path: LineAttributes,
	width: number,
	budget: { cut: number },
): { d: string; width: number; look?: Record<string, string> }[] {
	const cap = path.getAttribute('stroke-linecap');
	const d = path.getAttribute('d') ?? '';
	const phase = path.getAttribute('stroke-dashoffset');
	if ((cap !== 'butt' && cap !== 'square') || budget.cut >= MAX_CUTS) {
		const dash = path.getAttribute('stroke-dasharray');
		const look = {
			...(dash && { 'stroke-dasharray': dash }),
			...(phase && { 'stroke-dashoffset': phase }),
		};
		return [{ d, width, look }];
	}
	const beyond = cap === 'square' ? width / 2 : 0;
	const parts = bluntLineEnds(d, width, beyond, dashesOf(path), Number(phase));
	budget.cut += parts.line.length + parts.squares.length + parts.edges.length;
	const look = { 'stroke-linecap': 'butt' };
	return [
		{ d: parts.line, width, look },
		{ d: parts.squares, width, look },
		{ d: parts.edges, width: 0 },
	].filter((part) => part.d);
}

/** Path data of the dashes of an SVG path; undefined for a solid line, or one of too many dashes. */
export function dashedLine(path: LineAttributes): string | undefined {
	const dash = dashesOf(path);
	const phase = Number(path.getAttribute('stroke-dashoffset'));
	return dash && dashedPath(path.getAttribute('d') ?? '', dash, phase);
}
