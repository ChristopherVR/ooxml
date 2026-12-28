import { compoundStrands } from '../../drawingml/compound-line';
import { dashed } from '../../geometry/stroke-outline';
import type { Point2 } from '../../geometry/svg-path-types';
import { flattenPath } from '../solid-3d';
import type { VisioStyle } from '../model';
import { visioDashedOutline } from './dash-start';
import { visioLineDashLengths } from './line-dash';

/** CompoundType 1 to 4: the bands that Visio 16 draws (`line-outlines-native.md`) are those of DrawingML. */
const TYPES = ['sng', 'dbl', 'thickThin', 'thinThick', 'tri'] as const;

/** The strands of a line as the shares of its width where they start and end, from its left side. */
export const visioStrands = (compound: number | undefined): [number, number][] | undefined =>
	compoundStrands(TYPES[compound ?? 0])?.map(([middle, width]) => [
		0.5 + middle - width / 2,
		0.5 + middle + width / 2,
	]);

/** What the compound lines of a page may take: corners of their outlines, a few numbers each. */
export interface VisioCompoundBudget {
	points: number;
}
export const visioCompoundBudget = (): VisioCompoundBudget => ({ points: 200_000 });

/** Visio mitres a corner of 60 degrees, with a miter as long as twice the line's width, and none sharper. */
export const VISIO_MITER_LIMIT = 2.01;

const text = (value: number) => String(Math.round(value * 1e6) / 1e6 || 0);
const pair = ({ x, y }: Point2) => `${text(x)} ${text(y)}`;

/** Part of a line without a gap, and whether it ends where it starts. */
interface Run {
	points: Point2[];
	closed: boolean;
}

/**
 * The area that a double, thick-thin or triple line covers, for the path of one geometry section, or
 * undefined for a plain line and one that is too much to draw. The strands follow the line at a distance,
 * around the outside of a corner and up to the inside of it. A round end is not split.
 */
export function visioCompoundPath(
	path: string,
	style: VisioStyle,
	budget: VisioCompoundBudget,
): string | undefined {
	const strands = visioStrands(style.lineCompound);
	const { lineWidth: width, lineCap: cap = 'round' } = style;
	if (!strands || !(width > 0)) return undefined;
	const dash = style.linePattern > 1 ? visioLineDashLengths(style) : undefined;
	const outline = dash ? visioDashedOutline(path, style) : { path, offset: 0 };
	const parts = flattenPath(outline.path, 24);
	if (!parts) return undefined;
	const result: string[] = [];
	for (const part of parts) {
		const line = clean(part.points, part.closed);
		const runs = dash ? dashes(line, dash, outline.offset) : [line];
		if (!runs) return undefined;
		for (const run of runs) {
			// Two sides of up to three strands, with a corner or an arc at each point.
			budget.points -= (run.points.length + 2) * strands.length * 2;
			if (budget.points < 0) return undefined;
			result.push(runArea(run, strands, width, cap));
		}
	}
	return result.join(' ');
}

function clean(points: readonly Point2[], closed: boolean): Run {
	const kept: Point2[] = [];
	for (const point of points) {
		const last = kept.at(-1);
		if (!last || Math.hypot(point.x - last.x, point.y - last.y) > 1e-7) kept.push(point);
	}
	const [first, last] = [kept[0]!, kept.at(-1)!];
	if (closed && kept.length > 1 && Math.hypot(first.x - last.x, first.y - last.y) < 1e-7)
		kept.pop();
	if (closed && kept.length < 3) return { points: [...kept, first], closed: false };
	return { points: kept, closed };
}

/** The dashes of a line, each with the corners it goes around; undefined when there are too many. */
function dashes(
	{ points, closed }: Run,
	dash: readonly number[],
	offset: number,
): Run[] | undefined {
	// Visio does not join the last dash of a closed line to the first.
	const line = (closed ? [...points, points[0]!] : points).map(({ x, y }) => [x, y] as const);
	// A dot keeps a little length, for the direction of its ends.
	const least = 1e-5;
	const lengths = dash.map((length, index) =>
		index % 2 ? length - Math.max(0, least - dash[index - 1]!) : Math.max(length, least),
	);
	return dashed({ points: line, closed: false }, lengths, offset)
		?.map((piece) =>
			clean(
				piece.points.map(([x, y]) => ({ x, y })),
				false,
			),
		)
		.filter((run) => run.points.length > 1);
}

/** The outline of one run: every strand goes along its left side and back along its right one. */
function runArea(
	run: Run,
	strands: readonly (readonly [number, number])[],
	width: number,
	cap: NonNullable<VisioStyle['lineCap']>,
): string {
	const { closed } = run;
	let { points } = run;
	const unit = (a: Point2, b: Point2) => {
		const length = Math.hypot(b.x - a.x, b.y - a.y) || 1;
		return { x: (b.x - a.x) / length, y: (b.y - a.y) / length };
	};
	if (points.length < 2) return '';
	const half = width / 2;
	if (!closed && cap === 'square') {
		const [start, end] = [unit(points[1]!, points[0]!), unit(points.at(-2)!, points.at(-1)!)];
		const [first, last] = [points[0]!, points.at(-1)!];
		points = [
			{ x: first.x + start.x * half, y: first.y + start.y * half },
			...points.slice(1, -1),
			{ x: last.x + end.x * half, y: last.y + end.y * half },
		];
	}
	const back = [...points].reverse();
	const round = cap === 'round';
	const area = strands.map(([from, to]) => {
		const outer = side(points, half - from * width, closed, round);
		const inner = side(back, to * width - half, closed, round);
		return closed ? `M ${outer} Z M ${inner} Z` : `M ${outer} L ${inner} Z`;
	});
	if (!closed && round) {
		const end = (at: Point2, before: Point2) => {
			const { x, y } = unit(before, at);
			const [ox, oy] = [-y * half, x * half];
			return `M ${pair({ x: at.x + ox, y: at.y + oy })} A ${text(half)} ${text(half)} 0 0 0 ${pair({ x: at.x - ox, y: at.y - oy })} Z`;
		};
		area.push(end(points.at(-1)!, points.at(-2)!), end(points[0]!, points[1]!));
	}
	return area.join(' ');
}

/** The line `distance` to the left of another one, without its first command. */
function side(
	points: readonly Point2[],
	distance: number,
	closed: boolean,
	round: boolean,
): string {
	const count = points.length;
	const lefts = Array.from({ length: closed ? count : count - 1 }, (_, i) => {
		const [a, b] = [points[i]!, points[(i + 1) % count]!];
		const length = Math.hypot(b.x - a.x, b.y - a.y);
		return { x: (a.y - b.y) / length, y: (b.x - a.x) / length, length };
	});
	const shifted = (point: Point2, { x, y }: Point2, by = distance) => ({
		x: point.x + x * by,
		y: point.y + y * by,
	});
	const out: string[] = [];
	for (let i = 0; i < count; i++) {
		const point = points[i]!;
		const before = lefts[i - 1] ?? (closed ? lefts.at(-1) : undefined),
			after = lefts[i];
		if (!before || !after) {
			out.push(pair(shifted(point, (after ?? before)!)));
			continue;
		}
		const cross = before.x * after.y - before.y * after.x,
			dot = before.x * after.x + before.y * after.y;
		const inside = cross * distance > 0;
		// How far the two sides run on to their meeting point, for a distance of one.
		const reach = Math.abs(cross) / Math.max(1e-9, 1 + dot);
		const meet = () => {
			const scale = distance / (1 + dot);
			return pair({
				x: point.x + (before.x + after.x) * scale,
				y: point.y + (before.y + after.y) * scale,
			});
		};
		const [one, two] = [pair(shifted(point, before)), pair(shifted(point, after))];
		if (Math.abs(cross) < 0.05 && dot > 0) out.push(meet());
		else if (inside) {
			if (reach * Math.abs(distance) <= Math.min(before.length, after.length)) out.push(meet());
			else out.push(one, pair(point), two);
		} else if (round && distance) {
			const radius = text(Math.abs(distance));
			out.push(`${one} A ${radius} ${radius} 0 0 ${cross > 0 ? 1 : 0} ${two}`);
		} else if (Math.sqrt(2 / Math.max(1e-9, 1 + dot)) <= VISIO_MITER_LIMIT) out.push(meet());
		else out.push(one, two);
	}
	return out.join(' L ');
}
