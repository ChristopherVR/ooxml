import {
	bentPath,
	boxChange,
	heldBends,
	holdAgain,
	lineGaps,
	near,
	refuseBend as refuse,
	wholeMove,
	type LineGaps,
} from './edit-connector-bend-hold';
import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import { visioWalkRoute } from './connector-route-walk';
import type { VisioWalkEnd } from './connector-route-sides';
import { glueBox, glueShape, glueSites, type ConnectorGlue } from './edit-connector';
import { ENDS, routeBox, type End } from './edit-connector-layout';
import { drawnEnd } from './edit-connector-outline';
import { cells, setCell } from './edit-geometry-cells';
import {
	effectiveCells,
	effectiveNumber,
	isRoutedConnectorMaster,
	stencilTemplate,
} from './edit-stencil-connector';
import { runsOn } from './line-jumps';

/**
 * Straight connectors that were bent by hand. Recorded from Visio 16
 * (`__fixtures__/bent-straight-moves-native.md`):
 *
 * - the bends stay where they are on the page and only the end that moves goes along; a connector
 *   moved as a whole, or with both the shapes it is glued to by whatever one step, takes its bends
 *   with it;
 * - an end glued to a whole shape keeps its place in the shape's box, and the line of a newly glued
 *   one ends where the run from the last bend to the middle of the shape meets it;
 * - ConFixedCode says whether Visio may lay the line out again: never (2), when it comes to run
 *   through a shape it is glued to (3, which bending writes), or with any change (0 and 4 to 6).
 *   Then it is a straight line again.
 */

/** So much of a line, in inches, within what a shape draws surely makes Visio straighten it. */
const THROUGH = 0.75;
const EDGES = ['minX', 'minY', 'maxX', 'maxY'] as const;
const distance = (a: VisioRoutePoint, b: VisioRoutePoint) => Math.hypot(a.x - b.x, a.y - b.y);

/** Whether a run has a jump with corners, which looks as bends do. */
function jumps(path: readonly VisioRoutePoint[]): boolean {
	for (let from = 1; from < path.length - 3; from++)
		for (let to = from + 2; to < Math.min(path.length - 1, from + 9); to++)
			if (
				runsOn(path[from - 1]!, path[from]!, path[to]!) &&
				runsOn(path[from]!, path[to]!, path[to + 1]!) &&
				!runsOn(path[from - 1]!, path[from]!, path[from + 1]!)
			)
				return true;
	return false;
}

/** The part of a segment within a box, as shares of its length. */
function within(
	from: VisioRoutePoint,
	to: VisioRoutePoint,
	box: VisioRouteBox,
): readonly [number, number] | undefined {
	let [start, end] = [0, 1];
	for (const [at, by, low, high] of [
		[from.x, to.x - from.x, box.minX, box.maxX],
		[from.y, to.y - from.y, box.minY, box.maxY],
	] as const) {
		if (Math.abs(by) < 1e-12) {
			if (at < low || at > high) return undefined;
			continue;
		}
		const [one, two] = [(low - at) / by, (high - at) / by];
		start = Math.max(start, Math.min(one, two));
		end = Math.min(end, Math.max(one, two));
	}
	return (end - start) * distance(from, to) > 1e-6 ? [start, end] : undefined;
}

type Crossing = 'none' | 'through' | 'unknown';
/** Whether the line from a glued end to the next bend runs through the shape of that end. */
function leaves(
	from: VisioRoutePoint,
	to: VisioRoutePoint,
	box: VisioRouteBox,
	gap: LineGaps,
	/** Where the line, coming from the bend, first meets what the shape draws. */
	met: VisioRoutePoint | undefined,
	/** An end on a connection point may lie anywhere in its shape. */
	fixed: boolean,
): Crossing {
	const part = within(from, to, box);
	if (!part) return 'none';
	const level = near(from.y, box.minY) || near(from.y, box.maxY),
		plumb = near(from.x, box.minX) || near(from.x, box.maxX);
	const inside = part[1] * distance(from, to);
	const drawn = met && distance(from, met);
	if ((level || plumb) && (drawn === undefined ? fixed : Math.abs(drawn - inside) < 1e-4)) {
		if (part[1] > 1 - 1e-9) return 'unknown';
		const out = { x: from.x + part[1] * (to.x - from.x), y: from.y + part[1] * (to.y - from.y) };
		// Visio lets the line cut off a corner within twice the distance between lines.
		const beside = level && (near(out.x, box.minX) || near(out.x, box.maxX)),
			over = plumb && (near(out.y, box.minY) || near(out.y, box.maxY));
		if (!beside && !over) return 'through';
		const [away, twice] = beside
			? [Math.abs(out.x - from.x), 2 * (gap.x ?? NaN)]
			: [Math.abs(out.y - from.y), 2 * (gap.y ?? NaN)];
		// Recorded to a thousandth of an inch on both sides.
		return away < twice - 1e-3 ? 'none' : away > twice + 1e-3 ? 'through' : 'unknown';
	}
	if (drawn === undefined || fixed) return 'unknown';
	// From a bend within the shape the line meets the outline only at its end, though all of it is
	// inside. Visio straightens most lines with a bend in the box of the shape, but not all.
	if (drawn < 1e-4) return part[1] > 1 - 1e-9 ? 'unknown' : 'none';
	return drawn > THROUGH ? 'through' : 'unknown';
}

/**
 * The page path of a bent straight connector whose ends were moved, without one when Visio makes it
 * a straight line again. Undefined for a connector that has no bends.
 */
export function keptBends(
	root: Element,
	glue: ConnectorGlue,
	walk: (end: End) => VisioWalkEnd,
	options: {
		free?: Partial<Record<End, VisioRoutePoint>> | undefined;
		/** The end that was glued just now. */
		glued?: End | undefined;
	},
): { path?: readonly VisioRoutePoint[] } | undefined {
	const { shape } = glue;
	if (!bentPath(shape)) return undefined;
	const code = effectiveNumber(effectiveCells(shape), 'ConFixedCode', 0);
	if (![1, 2, 3].includes(code)) return {};
	// What Visio does with the bends of a master with a transform of its own is not recorded.
	if (isRoutedConnectorMaster(stencilTemplate(shape)!))
		return refuse('its stencil places it by formulas of its own');
	const before = heldBends(shape);
	if (!before) return refuse('it was drawn or grouped in the same step, or is part of a group');
	if (jumps(before.path)) return refuse('a line jump in it cannot be told from its bends');
	const { free = {}, glued } = options;
	const path = before.path.map((point) => ({ ...point }));
	const last = path.length - 1;
	const place = { begin: 0, end: last } as const;
	const next = { begin: path[1]!, end: path[last - 1]! } as const;
	if (free.begin && free.end) {
		const by = { x: free.begin.x - path[0]!.x, y: free.begin.y - path[0]!.y };
		if (!near(free.end.x - path[last]!.x, by.x) || !near(free.end.y - path[last]!.y, by.y))
			return refuse('both its ends would move apart');
		return { path: path.map(({ x, y }) => ({ x: x + by.x, y: y + by.y })) };
	}
	const by = wholeMove(root, glue);
	if (by) return { path: path.map(({ x, y }) => ({ x: x + by.x, y: y + by.y })) };
	if (code === 1) return refuse('whether Visio keeps its bends cannot be told');
	const bounds: Partial<Record<End, VisioRouteBox>> = {};
	const moved = new Set<End>();
	let sized = false;
	for (const end of ENDS) {
		const target = glue.ends[end];
		if (free[end]) path[place[end]] = free[end];
		if (!target) continue;
		const box = glueBox(root, target);
		const now = (bounds[end] = routeBox(box));
		const was = before.ends[end];
		if (end === glued) {
			path[place[end]] =
				target.point === undefined
					? (visioWalkRoute({ point: next[end] }, walk(end), 'straight')?.at(-1) ??
						refuse('the shape lies on its bend'))
					: glueSites(root, target)[0]!.point;
			moved.add(end);
			continue;
		}
		if (!was || was.target !== target.target) return refuse('its glue has changed');
		const how = boxChange(was.box, box);
		if (how === 'moved' && EDGES.every((edge) => near(was.bounds[edge], now[edge]))) continue;
		if (how === 'turned') return refuse('the shape it is glued to would be turned');
		sized ||= how === 'sized';
		moved.add(end);
		const old = path[place[end]]!;
		const along = (at: number, low: number, high: number, to: number, until: number) =>
			to + ((at - low) / (high - low)) * (until - to);
		path[place[end]] =
			target.point === undefined
				? {
						x: along(old.x, was.bounds.minX, was.bounds.maxX, now.minX, now.maxX),
						y: along(old.y, was.bounds.minY, was.bounds.maxY, now.minY, now.maxY),
					}
				: glueSites(root, target)[0]!.point;
	}
	if (code === 2 && !sized) return { path };
	if (moved.size > 1) return refuse('both shapes it is glued to would move at once');
	const gap = lineGaps(root);
	let unknown = false;
	for (const end of ENDS) {
		const box = bounds[end];
		if (!box) continue;
		const target = glue.ends[end]!;
		if (moved.has(end)) {
			const from = path[place[end]]!;
			const met = drawnEnd(root, glueShape(root, target.target), glueBox(root, target).transform, [
				next[end],
				from,
				box,
			]);
			const own = leaves(from, next[end], box, gap, met, target.point !== undefined);
			if (own === 'through' && !sized && end !== glued) return {};
			unknown ||= own !== 'none';
		}
		// The run at the other end, when it or this shape has moved.
		const other = end === 'begin' ? 'end' : 'begin';
		if (moved.has(end) || moved.has(other) || free[other])
			unknown ||= !!within(path[place[other]]!, next[other], box);
	}
	return unknown ? refuse('it would run through a shape it is glued to') : { path };
}

/** After a layout: what Visio writes for a line it straightened, and the place for the next edit. */
export function settleBends(root: Element, glue: ConnectorGlue, kept: boolean): void {
	const { shape } = glue;
	if (!kept) {
		const [begin, end] = ENDS.map((name) => glue.ends[name] && glue.ends[name].point === undefined);
		const code = begin ? (end ? 6 : 4) : end ? 5 : 0;
		if (code) setCell(shape, 'ConFixedCode', code);
		else {
			const own = cells(shape).get('ConFixedCode');
			own?.parentNode?.removeChild(own);
		}
	}
	holdAgain(root, glue);
}
