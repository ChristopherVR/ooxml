import { dashed } from '../../geometry/stroke-outline';
import { flattenPath } from '../solid-3d';

/** The dashes of a line as path data of their own; undefined when there are too many of them. */
export function dashedPath(d: string, dash: readonly number[], phase = 0): string | undefined {
	const parts: string[] = [];
	for (const { points, closed } of flattenPath(d) ?? []) {
		const line = { points: points.map(({ x, y }) => [x, y] as const), closed };
		const dashes = dashed(line, dash, phase);
		if (!dashes) return undefined;
		for (const piece of dashes)
			parts.push(`M ${piece.points.map(([x, y]) => `${x} ${y}`).join(' L ')}`);
	}
	return parts.join(' ');
}

/**
 * A line for a PDF writer that blurs whole lines with flat ends: the dashes are cut out and every end
 * gets a dot.
 */
export function dottedEnds(d: string, dash?: readonly number[], phase = 0): string {
	return ((dash && dashedPath(d, dash, phase)) || d).replace(/M[^MZ]*(?=M|$)/g, (part) => {
		const values = part.match(/-?[\d.]+(?:e[-+]?\d+)?/gi) ?? [];
		return `${part} M ${values.slice(0, 2).join(' ')} Z M ${values.slice(-2).join(' ')} Z `;
	});
}
