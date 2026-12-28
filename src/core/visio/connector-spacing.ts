import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import { segmentCrossesBox } from './connector-route-avoid';
import { sizeOf, spreadsLines, visioFacing, type VisioWalkEnd } from './connector-route-sides';
import {
	VISIO_ELBOW_LANES,
	visioFirstLane,
	visioFreeBands,
	visioLanes,
	visioLaneStyle,
	visioSideLanes,
} from './connector-lanes';
import type { VisioPageLayout } from './page-layout';

/**
 * How a page keeps the runs of its connectors apart (Page Setup > Layout and Routing), from its
 * cells. Lengths are drawing inches.
 * https://learn.microsoft.com/office/client-developer/visio/lineadjustfrom-cell-page-layout-section
 * https://learn.microsoft.com/office/client-developer/visio/lineadjustto-cell-page-layout-section
 */
export interface VisioConnectorSpacing {
	/** LineAdjustFrom: 0 parts unrelated lines, 1 all lines, 2 no lines, 3 what the style does. */
	separate: number;
	/** LineAdjustTo: 1 lays all lines together, 3 the related ones; 0 and 2 change nothing. */
	overlap: number;
	/** RouteStyle, for a connector that names no style of its own. */
	style: number;
	lineToLineX: number;
	lineToLineY: number;
	avenueSizeX: number;
	avenueSizeY: number;
	blockSizeX: number;
	blockSizeY: number;
}

/** Visio's values for a page that stores none of the cells. */
export const VISIO_CONNECTOR_SPACING_DEFAULTS: Readonly<VisioConnectorSpacing> = Object.freeze({
	separate: 0,
	overlap: 0,
	style: 0,
	lineToLineX: 0.125,
	lineToLineY: 0.125,
	avenueSizeX: 0.375,
	avenueSizeY: 0.375,
	blockSizeX: 0.25,
	blockSizeY: 0.25,
});

/** The spacing of a page from the layout cells it stores; `scale` turns them into page inches. */
export function visioConnectorSpacing(
	layout: Partial<VisioPageLayout> | undefined,
	scale = 1,
): VisioConnectorSpacing {
	const base = VISIO_CONNECTOR_SPACING_DEFAULTS;
	const length = (value: number | undefined, normal: number) => {
		const size = (value ?? normal) * scale;
		return Number.isFinite(size) && size > 0 ? Math.min(size, 1e4) : 0;
	};
	return {
		separate: layout?.lineAdjustFrom ?? base.separate,
		overlap: layout?.lineAdjustTo ?? base.overlap,
		style: layout?.routeStyle ?? base.style,
		lineToLineX: length(layout?.lineToLineX, base.lineToLineX),
		lineToLineY: length(layout?.lineToLineY, base.lineToLineY),
		avenueSizeX: length(layout?.avenueSizeX, base.avenueSizeX),
		avenueSizeY: length(layout?.avenueSizeY, base.avenueSizeY),
		blockSizeX: length(layout?.blockSizeX, base.blockSizeX),
		blockSizeY: length(layout?.blockSizeY, base.blockSizeY),
	};
}

/** Another connector already on the page: its route and the shapes its ends are glued to. */
export interface VisioSpacedRoute {
	points: readonly VisioRoutePoint[];
	targets: ReadonlySet<string>;
}

/** The connector to place, beside its route. */
export interface VisioSpacedConnector {
	targets: ReadonlySet<string>;
	/** Its own ShapeRouteStyle; 0 takes the page's. */
	style?: number;
	/** The shapes or points it joins. A missing end stays where the route put it. */
	begin?: VisioWalkEnd | undefined;
	end?: VisioWalkEnd | undefined;
	/** The route is the walking one of Visio, so its middle run lies in the first lane. */
	walked?: boolean;
	/** The axis across the straight line that joins the two shapes when nothing is in its way. */
	across?: 'x' | 'y';
	/** The other ways between the two shapes, for a line that lies on the first one. */
	others?: readonly (readonly VisioRoutePoint[])[];
}

const EPSILON = 1e-6;
/** The most line spacings a run of a route that is not Visio's own moves away from its place. */
const MAX_STEPS = 6;
/** Two runs on one line are in each other's way on a side up to this distance between them. */
const SIDE_REACH = 0.6;
/** LineToNode: what a run keeps from the side of a shape it runs along. */
const NODE_SPACE = 0.125;

type Axis = 'x' | 'y';
type Segment = { a: VisioRoutePoint; b: VisioRoutePoint };
const horizontal = ({ a, b }: Segment) =>
	Math.abs(a.y - b.y) < EPSILON && Math.abs(a.x - b.x) > EPSILON;
const vertical = ({ a, b }: Segment) =>
	Math.abs(a.x - b.x) < EPSILON && Math.abs(a.y - b.y) > EPSILON;

/** The length two axis-aligned runs share on one line; negative is the distance between them. */
function shared(one: Segment, other: Segment, tolerance: number): number {
	const flat = horizontal(one);
	if (flat ? !horizontal(other) : !vertical(one) || !vertical(other)) return -Infinity;
	const across: Axis = flat ? 'y' : 'x',
		along: Axis = flat ? 'x' : 'y';
	if (Math.abs(one.a[across] - other.a[across]) > tolerance) return -Infinity;
	return (
		Math.min(Math.max(one.a[along], one.b[along]), Math.max(other.a[along], other.b[along])) -
		Math.max(Math.min(one.a[along], one.b[along]), Math.min(other.a[along], other.b[along]))
	);
}

const segments = (points: readonly VisioRoutePoint[]): Segment[] =>
	points.slice(1).map((b, index) => ({ a: points[index]!, b }));

/** Where the line from `from` through `through` first meets what a shape draws, or its box. */
function sideEnd(
	shape: NonNullable<VisioWalkEnd['shape']>,
	from: VisioRoutePoint,
	through: VisioRoutePoint,
): VisioRoutePoint {
	const drawn = shape.drawnEnd?.(from, through);
	// A line that meets nothing the shape draws ends at its box.
	if (drawn && Math.hypot(drawn.x - through.x, drawn.y - through.y) > EPSILON) return drawn;
	const dx = through.x - from.x,
		dy = through.y - from.y;
	let best = 1;
	for (const [index, p] of shape.corners.entries()) {
		const q = shape.corners[(index + 1) % shape.corners.length]!;
		const ex = q.x - p.x,
			ey = q.y - p.y;
		const det = dx * ey - dy * ex;
		if (Math.abs(det) <= 1e-9) continue;
		const t = ((p.x - from.x) * ey - (p.y - from.y) * ex) / det;
		const u = ((p.x - from.x) * dy - (p.y - from.y) * dx) / det;
		if (t > 0 && t < best && u >= -EPSILON && u <= 1 + EPSILON) best = t;
	}
	return { x: from.x + dx * best, y: from.y + dy * best };
}

/** The low and high end of a shape along an axis. */
const extent = (box: VisioRouteBox, axis: Axis) =>
	axis === 'x' ? { low: box.minX, high: box.maxX } : { low: box.minY, high: box.maxY };

/**
 * Lay a right-angle route beside the connectors it would lie on, the way Visio 16 was recorded
 * doing it (`connector-lanes-native.json`). Lines on a side without connection points spread along
 * that side whatever the page says. A line between shapes with connection points goes over another
 * side. Middle runs take the lanes of the routing style, for the lines the page keeps apart.
 * Lines that are already there stay where they are.
 */
export function spaceVisioRoute(
	points: readonly VisioRoutePoint[],
	connector: VisioSpacedConnector,
	others: readonly VisioSpacedRoute[],
	spacing: VisioConnectorSpacing,
	obstacles: readonly VisioRouteBox[] = [],
): VisioRoutePoint[] {
	let result = points.map((point) => ({ ...point }));
	if (result.length < 2) return result;
	const style = connector.style || spacing.style;
	const all = others.flatMap((other) => segments(other.points));
	const { begin, end } = connector;
	const blocked = (one: VisioRoutePoint, two: VisioRoutePoint) =>
		obstacles.some((box) => segmentCrossesBox(one, two, box));
	const lineOf = (axis: Axis) => (axis === 'y' ? spacing.lineToLineY : spacing.lineToLineX);
	/** Another line on this run, or close to it on the same level. */
	const occupied = (run: Segment, tolerance: number) =>
		all.some((other) => shared(run, other, tolerance) > -SIDE_REACH);
	const rightAngle = style === 0 || style === 1;

	const only = result.length === 2 ? { a: result[0]!, b: result[1]! } : undefined;
	const axis =
		connector.across ?? (only && horizontal(only) ? 'y' : only && vertical(only) ? 'x' : undefined);
	const spreads = axis && spreadsLines(style, axis === 'y' ? 'x' : 'y');
	if (spreads && only && !begin?.shape?.floating !== !end?.shape?.floating) {
		// The end on a side without connection points lies level with the other end.
		const near = begin?.shape?.floating ? begin.shape : end!.shape!;
		const [own, far] = near === begin?.shape ? [0, 1] : [1, 0];
		result[own] = sideEnd(near, result[far]!, { ...near.center, [axis]: result[far]![axis] });
	}
	if (axis && begin?.shape?.floating && end?.shape?.floating) {
		const flat = axis === 'y';
		if (spreads) {
			const along: Axis = flat ? 'x' : 'y';
			const one = extent(begin.shape.bounds, axis),
				two = extent(end.shape.bounds, axis);
			const stretch = { low: Math.max(one.low, two.low), high: Math.min(one.high, two.high) };
			const from = begin.shape.center[along],
				to = end.shape.center[along];
			const between = obstacles.filter((box) => {
				const { low, high } = extent(box, along);
				return high > Math.min(from, to) && low < Math.max(from, to);
			});
			const bands = visioFreeBands(
				stretch,
				between.map((box) => extent(box, axis)),
			);
			const line = lineOf(axis);
			for (const at of visioSideLanes(stretch, bands, line, !flat)) {
				const p = { ...begin.shape.center, [axis]: at },
					q = { ...end.shape.center, [axis]: at };
				const moved = { a: sideEnd(begin.shape, q, p), b: sideEnd(end.shape, p, q) };
				if (occupied(moved, Math.max(1e-4, line / 8))) continue;
				if (blocked(moved.a, moved.b)) continue;
				return [moved.a, moved.b];
			}
		}
	}

	if (rightAngle && connector.others?.length) {
		// The first of the ways between the two shapes with the fewest lines on its longest run.
		const crowd = (path: readonly VisioRoutePoint[]) => {
			const size = ({ a, b }: Segment) => Math.hypot(b.x - a.x, b.y - a.y);
			const longest = segments(path).reduce((best, run) => (size(run) > size(best) ? run : best));
			return others.filter((other) =>
				segments(other.points).some((run) => shared(longest, run, 1e-4) > EPSILON),
			).length;
		};
		let least = crowd(result);
		for (const way of least ? connector.others : []) {
			if (segments(way).some(({ a, b }) => blocked(a, b))) continue;
			const count = crowd(way);
			if (count >= least) continue;
			result = way.map((point) => ({ ...point }));
			least = count;
		}
	}

	const bent = points[1]!;
	if (rightAngle && result.length === 3)
		for (const [index, side, far] of [
			[0, begin, result[2]!],
			[1, end, result[0]!],
		] as const) {
			if (!side?.shape?.floating) continue;
			const outer = index ? 2 : 0;
			const run = { a: result[index]!, b: result[index + 1]! };
			const flat = horizontal(run);
			if (!flat && !vertical(run)) continue;
			const axis: Axis = flat ? 'y' : 'x';
			const { low, high } = extent(side.shape.bounds, axis);
			const half = (high - low) / 2,
				middle = (low + high) / 2,
				toward = Math.sign(far[axis] - middle) || 1;
			const bend = result[1]!;
			const other = result[2 - outer]!;
			for (const share of VISIO_ELBOW_LANES) {
				const at = share ? middle + share * toward * half : run.a[axis];
				// The other run keeps its direction, and room beside the shape it comes from.
				if ((at - other[axis]) * Math.sign(bend[axis] - other[axis]) < NODE_SPACE - EPSILON)
					continue;
				const corner = { ...bend, [axis]: at };
				const edge = share
					? sideEnd(side.shape, corner, { ...side.shape.center, [axis]: at })
					: result[outer]!;
				// Each end looks for its place as if the other one had not moved.
				const seen = { ...bent, [axis]: at };
				if (occupied({ a: edge, b: seen }, Math.max(1e-4, half / 64))) continue;
				if (blocked(edge, corner) || blocked(corner, other)) continue;
				result[outer] = edge;
				result[1] = corner;
				break;
			}
		}

	const above = visioFacing(
		sizeOf(begin ?? { point: result[0]! }),
		sizeOf(end ?? { point: result.at(-1)! }),
		'y',
	);
	const boxes = [...obstacles];
	if (begin?.shape) boxes.push(begin.shape.bounds);
	if (end?.shape) boxes.push(end.shape.bounds);
	for (let index = 1; index + 2 < result.length; index++) {
		const before = result[index - 1]!,
			after = result[index + 2]!;
		const a = result[index]!,
			b = result[index + 1]!;
		const run = { a, b };
		const flat = horizontal(run);
		if (!flat && !vertical(run)) continue;
		const axis: Axis = flat ? 'y' : 'x';
		const lanes = visioLaneStyle(style, axis, above);
		if (!lanes) continue;
		const parted = (other: VisioSpacedRoute): boolean => {
			if (lanes.kind === 'middle' || lanes.kind === 'avenue') return false;
			if (spacing.overlap === 1 || spacing.separate === 2) return false;
			if (![...other.targets].some((target) => connector.targets.has(target))) return true;
			if (spacing.overlap === 3) return false;
			return spacing.separate === 1 || (spacing.separate === 3 && lanes.related);
		};
		const line = lineOf(axis);
		// Every place of this run has the same length, so only the runs beside it can be in its way.
		const blockers = others
			.filter(parted)
			.flatMap((other) => segments(other.points))
			.filter((other) => shared(run, other, Infinity) > EPSILON);
		const taken = (candidate: Segment, tolerance: number) =>
			blockers.reduce((most, other) => Math.max(most, shared(candidate, other, tolerance)), 0);
		const fits = (at: number): boolean => {
			if (Math.sign(a[axis] - before[axis]) * (at - before[axis]) <= EPSILON) return false;
			if (Math.sign(after[axis] - a[axis]) * (after[axis] - at) <= EPSILON) return false;
			const one = { ...a, [axis]: at },
				two = { ...b, [axis]: at };
			return !boxes.some(
				(box) =>
					segmentCrossesBox(one, two, box) ||
					segmentCrossesBox(before, one, box) ||
					segmentCrossesBox(two, after, box),
			);
		};
		const place = (at: number, tolerance: number): boolean => {
			if (!fits(at)) return false;
			if (taken({ a: { ...a, [axis]: at }, b: { ...b, [axis]: at } }, tolerance) > EPSILON)
				return false;
			a[axis] = at;
			b[axis] = at;
			return true;
		};
		// A run that turns back is not one between two sides: it only keeps clear of other lines.
		const across = after[axis] - before[axis];
		const between = result.length === 4 && (a[axis] - before[axis]) * (after[axis] - a[axis]) > 0;
		if (connector.walked && between) {
			const from = lanes.fromEnd ? after[axis] : before[axis];
			const way = lanes.fromEnd ? -Math.sign(across) : Math.sign(across);
			const along: Axis = flat ? 'x' : 'y';
			const settings = {
				line,
				avenue: axis === 'x' ? spacing.avenueSizeX : spacing.avenueSizeY,
				block: axis === 'x' ? spacing.blockSizeX : spacing.blockSizeY,
				across: Math.abs(across),
				increasing: way > 0,
				rising: b[along] > a[along],
			};
			const first = from + way * visioFirstLane(lanes.kind, settings);
			const run = { a: { ...a, [axis]: first }, b: { ...b, [axis]: first } };
			const length = taken(run, 1e-4);
			const list = length > EPSILON ? visioLanes(lanes.kind, settings, length) : [];
			if (!list.some((distance) => place(from + way * distance, 1e-4)) && fits(first)) {
				a[axis] = first;
				b[axis] = first;
			}
			continue;
		}
		if (line <= 0 || taken(run, line / 4) <= EPSILON) continue;
		const at = a[axis];
		for (let step = 1; step <= 2 * MAX_STEPS; step++)
			if (place(at + Math.ceil(step / 2) * line * (step % 2 ? 1 : -1), line / 4)) break;
	}
	return result;
}
