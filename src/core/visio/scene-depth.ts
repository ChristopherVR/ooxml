/**
 * What of the members of a group turned in 3-D lies inside another one (`solids-in-groups-native.md`).
 * Loaded on demand with `scene-order.ts`.
 */
import { closedOutline, visioFillOutline } from './fill-outline';
import type { VisioShape } from './model';
import { hasBevelSize } from './bevel-3d';
import { apply } from './scene-3d';
import { flattenPath, type Point2 } from './solid-3d';
import { bevelSurface, PROFILE_STEPS } from './relief/bevel-profiles';
import { isClear, WIRE_FRAME } from './relief/light-rigs';

type Range = readonly [low: number, high: number];
/** The flat front of an opaque shape, in the frame of its group. */
export interface Face {
	/** How high it lies, and how far down the shape reaches behind it. */
	level: number;
	bottom: number;
	/** Points of its outline. */
	points: number;
	/** Whether a box lies on it, and nowhere on the bevel around it. */
	holds(x: Range, y: Range): boolean;
	/** Whether a box lies within the outline of the whole shape. */
	spans(x: Range, y: Range): boolean;
}

const smaller = ([low, high]: Range): Range => [low + 1e-6, high - 1e-6];
/** How far a segment stays away from a box; 0 where they meet. */
function gap(a: Point2, b: Point2, [left, right]: Range, [low, high]: Range): number {
	let [from, to] = [0, 1];
	for (const [start, step, least, most] of [
		[a.x, b.x - a.x, left, right],
		[a.y, b.y - a.y, low, high],
	] as const) {
		if (step === 0 && (start < least || start > most)) from = 2;
		if (step === 0) continue;
		const [p, q] = [(least - start) / step, (most - start) / step];
		from = Math.max(from, Math.min(p, q));
		to = Math.min(to, Math.max(p, q));
	}
	if (from <= to) return 0;
	const out = (value: number, least: number, most: number) =>
		Math.max(least - value, 0, value - most);
	const long = (b.x - a.x) ** 2 + (b.y - a.y) ** 2;
	return Math.min(
		...[a, b].map(({ x, y }) => Math.hypot(out(x, left, right), out(y, low, high))),
		...[left, right].flatMap((x) =>
			[low, high].map((y) => {
				const along = ((x - a.x) * (b.x - a.x) + (y - a.y) * (b.y - a.y)) / long || 0;
				const t = Math.max(0, Math.min(1, along));
				return Math.hypot(x - a.x - t * (b.x - a.x), y - a.y - t * (b.y - a.y));
			}),
		),
	);
}

/** The face of a member that hides what lies behind it; `unit` is how many inches one local unit measures. */
export function faceOf(shape: VisioShape, unit: number): Face | undefined {
	const { style, geometry, hidden, transform, children } = shape;
	const { bevel, fillGradient } = style;
	const filled = geometry.filter((section) => section.fill);
	if (
		hidden ||
		// What is in a group can lie on both sides of another member.
		children.length ||
		filled.length !== 1 ||
		filled[0]!.pattern?.fill ||
		style.fill === 'none' ||
		style.fillPattern ||
		style.fillOpacity < 1 ||
		fillGradient?.stops.some((stop) => stop.opacity < 1) ||
		(bevel && (isClear(bevel.material) || bevel.material === WIRE_FRAME))
	)
		return undefined;
	const outlines = flattenPath(closedOutline(visioFillOutline(filled[0]!.path)));
	if (outlines?.length !== 1) return undefined;
	const points = outlines[0]!.points.map(({ x, y }) => apply(transform, x, y));
	const sized = hasBevelSize(bevel);
	const rise = sized ? bevelSurface(bevel.type).heights[PROFILE_STEPS]! : 1;
	const margin = sized ? bevel.width / unit : 0;
	const inside = (x: number, y: number) =>
		points.reduce((odd, a, i) => {
			const b = points[(i + 1) % points.length]!;
			const crossed = a.y > y !== b.y > y && x < a.x + ((y - a.y) / (b.y - a.y)) * (b.x - a.x);
			return crossed ? !odd : odd;
		}, false);
	const within = (least: number) => (x: Range, y: Range) =>
		inside((x[0] + x[1]) / 2, (y[0] + y[1]) / 2) &&
		// A box that touches an edge is inside, and one across it is not.
		points.every(
			(a, i) =>
				gap(a, points[(i + 1) % points.length]!, smaller(x), smaller(y)) >
				Math.max(0, least - 1e-6),
		);
	const top = style.rotation3d?.distance ?? 0;
	const height = sized ? bevel.height : 0;
	return {
		level: (top + (rise - 1) * height) / unit,
		bottom: (top - height - (bevel ? (style.extrusion?.depth ?? 0) : 0)) / unit,
		points: points.length,
		holds: within(margin),
		spans: within(0),
	};
}
