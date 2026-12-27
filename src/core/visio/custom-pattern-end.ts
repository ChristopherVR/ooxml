import { layoutVisioArrowPath, visioArrowPlacement } from './arrow-path';
import type { VisioFilledArrow } from './filled-arrow';
import type { VisioGeometry, VisioPatternPaint } from './model';
import { parsePath } from '../geometry/absolute-svg-path';
import { spend, type PatternBudget } from './custom-pattern-budget';
import { patternPaints, type PatternInks } from './custom-pattern-paint';
import { lineRows } from './custom-pattern-path';
import type { PatternSource } from './custom-pattern-source';

/** How a line end behaves: the PatternFlags of its master. */
const UPRIGHT = 256;
export const SCALED_END = 1024;
/** Height of a line end in line widths, by the size cell (0 very small to 6 colossal). */
const SIZES = [0.4, 0.6, 1, 1.4, 1.8, 4.6, 9.6];
export const lineEndScale = (source: PatternSource, lineWidth: number, size: number): number =>
	(lineWidth * (SIZES[size] ?? 1)) / source.height;

export interface CustomEnd {
	source: PatternSource;
	scale: number;
}
type Ends = Partial<Record<'start' | 'end', CustomEnd>>;

/** The line is cut back to the left edge of the line end's region. */
function cut(end: CustomEnd | undefined): VisioFilledArrow | undefined {
	if (!end) return undefined;
	const setback = Math.max(0, end.source.pin[0] * end.scale);
	return { path: '', filled: true, setback, beginSetback: setback * 0.99 };
}

/** A straight line shorter than its cuts runs between them all the same, the other way round. */
function crossedLine(
	path: string,
	start: number,
	end: number,
	budget: PatternBudget,
): string | undefined {
	const segments = parsePath(path) ?? [];
	spend(budget, 'work', Math.ceil(segments.length / 8));
	// A long curve is not sampled only to learn that it is no straight line.
	if (segments.filter(({ t }) => t !== 'M').length !== 1) return undefined;
	const [row, ...more] = lineRows(path, budget);
	if (!row?.straight || more.length || start + end < row.length) return undefined;
	const { p0, o0 } = row.intervals[0]!;
	const at = (s: number) => [p0[0] + o0[1] * s, p0[1] - o0[0] * s].join(' ');
	return `M ${at(start)} L ${at(row.length - end)}`;
}

/**
 * Line ends from masters, measured in Visio 16. The root shape's pin lies on the end of the line and
 * the master's x axis points outwards along it, or along the shape's own angle for an upright one.
 */
export function lineEndPaints(
	ends: Ends,
	geometry: Pick<VisioGeometry, 'ends'>,
	path: string,
	angle: number,
	inks: PatternInks,
	budget: PatternBudget,
): { path: string; paints: VisioPatternPaint[] } {
	const cuts = [cut(ends.start), cut(ends.end)] as const;
	const crossed = crossedLine(path, cuts[0]?.setback ?? 0, cuts[1]?.setback ?? 0, budget);
	const layout = crossed ? undefined : layoutVisioArrowPath(path, ...cuts, geometry.ends);
	const line = layout?.path ?? path;
	const paints: VisioPatternPaint[] = [];
	for (const side of ['start', 'end'] as const) {
		const end = ends[side];
		const place = end && visioArrowPlacement(line, side, layout?.[`${side}Setback`] ?? 0);
		if (!end || !place) continue;
		const { source, scale } = end;
		const turn = source.flags & UPRIGHT ? [Math.cos(angle), Math.sin(angle)] : place;
		const [x, y] = [turn[0]! * scale, turn[1]! * scale];
		const [px, py] = source.pin;
		const matrix = [x, y, -y, x, place[4] - x * px + y * py, place[5] - y * px - x * py] as const;
		paints.push(...patternPaints(source, [{ matrix }], inks, budget));
	}
	return { path: crossed ?? line, paints };
}
