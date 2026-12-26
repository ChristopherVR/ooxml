import type { AffineMatrix } from '../geometry/affine';
import type { PathSegment } from '../geometry/absolute-svg-path';
import type { Xy } from './custom-pattern-path';
import { mapSegments, type PatternItem } from './custom-pattern-source';

/** Where one repeat goes: moved as it is, or bent along a line. */
export type Placement =
	| { matrix: AffineMatrix }
	| {
			at: (point: Xy) => Xy;
			/** Values of x in the pattern where the line changes direction at once. */
			breaks: readonly number[];
	  };
export type Box = readonly [left: number, bottom: number, right: number, top: number];
export interface Outline {
	path: string;
	box: Box;
}
export class PatternLimit extends Error {}
/** What the custom patterns of one read may still add to the drawing. */
export interface PatternBudget {
	nodes: number;
	paints: number;
	/** Gradient stops, and characters of path data. */
	stops: number;
	characters: number;
	/** The size of the page as SVG, as its export estimates it (`estimatePageSvgBytes`). */
	output: number;
	checkTime: () => void;
}
/** Path commands for one shape; more would be slow to draw. */
export const MAX_SHAPE_NODES = 60_000;

export function spend(
	budget: PatternBudget,
	kind: Exclude<keyof PatternBudget, 'checkTime'>,
	amount: number,
): void {
	if (!(amount <= budget[kind])) throw new PatternLimit();
	budget[kind] -= amount;
	budget.checkTime();
}

/** How far a bent outline may lie from the exact one, in inches. */
const TOLERANCE = 0.0004;
const MAX_DEPTH = 7;
const text = (value: number) => String(Math.round(value * 1e5) / 1e5 || 0);

function boxOf(segments: readonly PathSegment[]): Box {
	let [left, bottom, right, top] = [Infinity, Infinity, -Infinity, -Infinity];
	let [x, y] = [0, 0];
	const add = (px: number, py: number) => {
		left = Math.min(left, px);
		right = Math.max(right, px);
		bottom = Math.min(bottom, py);
		top = Math.max(top, py);
	};
	for (const segment of segments) {
		if (segment.t === 'Z') continue;
		add(segment.x, segment.y);
		if (segment.t === 'C')
			for (let i = 1; i < 16; i++) {
				const t = i / 16,
					u = 1 - t;
				const [a, b, c, d] = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t];
				add(
					a * x + b * segment.x1 + c * segment.x2 + d * segment.x,
					a * y + b * segment.y1 + c * segment.y2 + d * segment.y,
				);
			}
		[x, y] = [segment.x, segment.y];
	}
	return [left, bottom, right, top];
}

/** Path data that starts at a given point and is relative from there. */
function relative(segments: readonly PathSegment[]): { first: Xy; rest: string } {
	const head = segments[0]!;
	const first: Xy = head.t === 'Z' ? [0, 0] : [head.x, head.y];
	let [x, y] = first,
		[startX, startY] = first;
	const rest: string[] = [];
	for (const segment of segments.slice(1)) {
		if (segment.t === 'Z') {
			rest.push('z');
			[x, y] = [startX, startY];
			continue;
		}
		const pair = (px: number, py: number) => `${text(px - x)} ${text(py - y)}`;
		if (segment.t === 'C')
			rest.push(
				`c${pair(segment.x1, segment.y1)} ${pair(segment.x2, segment.y2)} ${pair(segment.x, segment.y)}`,
			);
		else rest.push(`${segment.t.toLowerCase()}${pair(segment.x, segment.y)}`);
		[x, y] = [segment.x, segment.y];
		if (segment.t === 'M') [startX, startY] = [x, y];
	}
	return { first, rest: rest.join('') };
}

/** The outline of an item at every place. Repeats that are only moved share one piece of text. */
export function outlines(
	item: PatternItem,
	places: readonly Placement[],
	budget: PatternBudget,
): Outline[] {
	const shared = new Map<string, { first: Xy; rest: string; box: Box }>();
	return places.map((place) => {
		if ('at' in place) return bent(item.segments, place, budget);
		const [a, b, c, d, e, f] = place.matrix;
		const key = `${a} ${b} ${c} ${d}`;
		let turned = shared.get(key);
		if (!turned) {
			const segments = mapSegments(item.segments, ([x, y]) => [a * x + c * y, b * x + d * y]);
			turned = { ...relative(segments), box: boxOf(segments) };
			shared.set(key, turned);
		}
		const { first, rest, box } = turned;
		return {
			path: `M${text(first[0] + e)} ${text(first[1] + f)}${rest}`,
			box: [box[0] + e, box[1] + f, box[2] + e, box[3] + f],
		};
	});
}

function bent(
	segments: readonly PathSegment[],
	{ at, breaks }: Extract<Placement, { breaks: unknown }>,
	budget: PatternBudget,
): Outline {
	const out: PathSegment[] = [];
	let start: Xy = [0, 0],
		cursor: Xy = start;
	const line = ([x, y]: Xy) => {
		spend(budget, 'nodes', 1);
		out.push({ t: 'L', x, y });
	};
	/** Straight pieces along `curve`, close to where the map puts it. */
	const follow = (
		curve: (t: number) => Xy,
		t0: number,
		p0: Xy,
		t1: number,
		p1: Xy,
		depth: number,
	) => {
		const far = [0.25, 0.5, 0.75].some((part) => {
			const [x, y] = at(curve(t0 + (t1 - t0) * part));
			return (
				Math.hypot(x - p0[0] - (p1[0] - p0[0]) * part, y - p0[1] - (p1[1] - p0[1]) * part) >
				TOLERANCE
			);
		});
		if (!far || depth >= MAX_DEPTH) return line(p1);
		const middle = (t0 + t1) / 2;
		const point = at(curve(middle));
		follow(curve, t0, p0, middle, point, depth + 1);
		follow(curve, middle, point, t1, p1, depth + 1);
	};
	const draw = (curve: (t: number) => Xy, stops: readonly number[]) => {
		let from = 0,
			point = at(curve(0));
		for (const stop of [...stops, 1]) {
			const next = at(curve(stop));
			follow(curve, from, point, stop, next, 0);
			[from, point] = [stop, next];
		}
	};
	const straight = (to: Xy) => {
		const from = cursor;
		const run = to[0] - from[0];
		const stops = breaks
			.map((x) => (x - from[0]) / run)
			.filter((t) => t > 1e-6 && t < 1 - 1e-6)
			.sort((a, b) => a - b);
		draw((t) => [from[0] + run * t, from[1] + (to[1] - from[1]) * t], stops);
		cursor = to;
	};
	for (const segment of segments) {
		if (segment.t === 'M') {
			start = cursor = [segment.x, segment.y];
			const [x, y] = at(cursor);
			spend(budget, 'nodes', 1);
			out.push({ t: 'M', x, y });
		} else if (segment.t === 'L') straight([segment.x, segment.y]);
		else if (segment.t === 'Z') {
			if (Math.hypot(start[0] - cursor[0], start[1] - cursor[1]) > 1e-9) straight(start);
			out.push(segment);
			cursor = start;
		} else {
			const [x0, y0] = cursor;
			const curve = (t: number): Xy => {
				const u = 1 - t;
				const [a, b, c, d] = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t];
				return [
					a * x0 + b * segment.x1 + c * segment.x2 + d * segment.x,
					a * y0 + b * segment.y1 + c * segment.y2 + d * segment.y,
				];
			};
			draw(curve, [0.25, 0.5, 0.75]);
			cursor = [segment.x, segment.y];
		}
	}
	const { first, rest } = relative(out);
	return { path: `M${text(first[0])} ${text(first[1])}${rest}`, box: boxOf(out) };
}
