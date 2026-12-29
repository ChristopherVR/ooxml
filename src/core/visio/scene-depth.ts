/**
 * What of the members of a group turned in 3-D lies inside another one (`solids-in-groups-native.md`).
 * Loaded on demand with `scene-order.ts`.
 */
import { closedOutline, visioFillOutline } from './fill-outline';
import type { VisioShape } from './model';
import { hasBevelSize, WIRE_FRAME } from './bevel-3d';
import { apply } from './scene-3d';
import { flattenPath, type Point2 } from './solid-3d';
import { bevelSurface, PROFILE_STEPS } from './relief/bevel-profiles';
import { isClear } from './relief/light-rigs';

type Range = readonly [low: number, high: number];
/** The flat front of a shape, in the frame of its group. */
export interface Face {
	/** The part behind the face still shows through its paint. */
	translucent: boolean;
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

/** The face of a member that covers what lies behind it; `unit` is how many inches one local unit measures. */
export function faceOf(shape: VisioShape, unit: number): Face | undefined {
	const { style, geometry, transform, children } = shape;
	const { bevel, fillGradient } = style;
	const filled = geometry.filter((section) => section.fill);
	if (
		// What is in a group can lie on both sides of another member.
		children.length ||
		filled.length !== 1 ||
		filled[0]!.pattern?.fill ||
		style.fill === 'none' ||
		style.fillPattern ||
		style.fillOpacity <= 0 ||
		fillGradient?.stops.some((stop) => stop.opacity < 1) ||
		bevel?.material === WIRE_FRAME
	)
		return undefined;
	const outlines = flattenPath(closedOutline(visioFillOutline(filled[0]!.path)));
	if (outlines?.length !== 1) return undefined;
	const points = outlines[0]!.points.map(({ x, y }) => apply(transform, x, y));
	const sized = hasBevelSize(bevel);
	const rise = sized ? bevelSurface(bevel.type).heights[PROFILE_STEPS]! : 1;
	const inset = sized ? bevel.width / unit : 0;
	const within = (least: number) => (x: Range, y: Range) => {
		const cx = (x[0] + x[1]) / 2;
		const cy = (y[0] + y[1]) / 2;
		// A box that touches an edge is inside, and one across it is not.
		const xs = smaller(x);
		const ys = smaller(y);
		const margin = Math.max(0, least - 1e-6);
		const left = xs[0] - margin,
			right = xs[1] + margin;
		const low = ys[0] - margin,
			high = ys[1] + margin;
		let inside = false;
		for (let i = 0; i < points.length; i++) {
			const a = points[i]!;
			const b = points[(i + 1) % points.length]!;
			if (a.y > cy !== b.y > cy && cx < a.x + ((cy - a.y) / (b.y - a.y)) * (b.x - a.x))
				inside = !inside;
			// Most edges of a detailed outline lie entirely beyond the box and its bevel.
			if (
				(a.x < left && b.x < left) ||
				(a.x > right && b.x > right) ||
				(a.y < low && b.y < low) ||
				(a.y > high && b.y > high)
			)
				continue;
			if (!(gap(a, b, xs, ys) > margin)) return false;
		}
		return inside;
	};
	const top = style.rotation3d?.distance ?? 0;
	const height = sized ? bevel.height : 0;
	return {
		translucent: style.fillOpacity < 1 || isClear(bevel?.material),
		level: (top + (rise - 1) * height) / unit,
		bottom: (top - height - (bevel ? (style.extrusion?.depth ?? 0) : 0)) / unit,
		points: points.length,
		holds: within(inset),
		spans: within(0),
	};
}
