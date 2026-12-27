import { dashed } from '../../geometry/stroke-outline';
import type { VisioStyle } from '../model';
import { flattenPath } from '../solid-3d';

/** Native dash lengths in physical page inches, including fixed square-cap dots. */
export function visioLineDashLengths(
	style: Pick<VisioStyle, 'lineDash' | 'lineWidth' | 'lineDashDotLength'>,
): number[] | undefined {
	return style.lineDash?.map((length, index) =>
		length === 0 && index % 2 === 0 ? (style.lineDashDotLength ?? 0) : length * style.lineWidth,
	);
}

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
