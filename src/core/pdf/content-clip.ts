/**
 * The clipping region of the graphics state (ISO 32000-1 section 8.5.4): its box, and as far as it
 * is known its outline, so what a clip that is not a rectangle leaves of a painted shape can be
 * given as a shape of its own (`content-cut.ts`, loaded by the first page that needs it).
 */
import type { PdfPathSegment } from './page-content';

export type Point = [number, number];

/** The clipping region's bounds in reading coordinates, and whether it is exactly that box. */
export interface ClipBox {
	x0: number;
	y0: number;
	x1: number;
	y1: number;
	rect: boolean;
	/** The region's outline, when it is not a rectangle and one path still describes it. */
	outline?: PdfPathSegment[];
	/** The outline is filled with the even-odd rule (`W*`). */
	evenOdd?: boolean;
	/** The region's corners, when it is a convex polygon other than a rectangle. */
	convex?: Point[];
	/** The region is what these two share; it is worked out when something is cut (`content-cut.ts`). */
	both?: readonly [ClipBox, ClipBox];
}

/** Nested clips each painted shape is measured against. */
const MAX_CHAIN = 16;

/** Corners a convex region may have: every shape painted in it is measured against each. */
const MAX_CORNERS = 32;
/** Nothing painted reaches into this. */
const EMPTY: ClipBox = {
	x0: Infinity,
	y0: Infinity,
	x1: -Infinity,
	y1: -Infinity,
	rect: true,
};

/** How far `p` is to the left of the line from `a` to `b`, times the line's length. */
const side = (a: Point, b: Point, p: Point) =>
	(b[0] - a[0]) * (p[1] - a[1]) - (b[1] - a[1]) * (p[0] - a[0]);

/** `points` as the corners of a convex polygon turning left, or undefined when they are not one. */
export function convexCorners(points: readonly Point[]): Point[] | undefined {
	if (points.length > MAX_CORNERS + 1) return undefined;
	const corners = points.filter((point, index) => {
		const next = points[(index + 1) % points.length]!;
		return Math.hypot(next[0] - point[0], next[1] - point[1]) > 1e-3;
	});
	if (corners.length < 3 || corners.length > MAX_CORNERS) return undefined;
	let turned = 0;
	let sign = 0;
	for (const [index, b] of corners.entries()) {
		const a = corners.at(index - 1)!;
		const c = corners[(index + 1) % corners.length]!;
		const cross = side(a, b, c);
		turned += Math.atan2(cross, (b[0] - a[0]) * (c[0] - b[0]) + (b[1] - a[1]) * (c[1] - b[1]));
		if (!cross) continue;
		if (sign && Math.sign(cross) !== sign) return undefined;
		sign = Math.sign(cross);
	}
	// A star turns the same way at every corner too, but more than once around.
	if (!sign || Math.abs(Math.abs(turned) - 2 * Math.PI) > 0.01) return undefined;
	return sign > 0 ? corners : corners.reverse();
}

type Box = Pick<ClipBox, 'x0' | 'y0' | 'x1' | 'y1'>;

/** The box of `points`; a loop, as a path can have more points than a call takes arguments. */
export function pointBounds(points: readonly (readonly [number, number])[]): Box {
	const box = { x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity };
	for (const [x, y] of points) {
		box.x0 = Math.min(box.x0, x);
		box.y0 = Math.min(box.y0, y);
		box.x1 = Math.max(box.x1, x);
		box.y1 = Math.max(box.y1, y);
	}
	return box;
}

const boxCovers = (outer: Box, inner: Box, tolerance: number): boolean =>
	outer.x0 <= inner.x0 + tolerance &&
	outer.y0 <= inner.y0 + tolerance &&
	outer.x1 >= inner.x1 - tolerance &&
	outer.y1 >= inner.y1 - tolerance;

/** Whether the shape through `points`, painted `reach` beyond them, stays in the region. */
export function insideClip(
	clip: ClipBox,
	points: readonly Point[],
	reach: number,
	tolerance: number,
): boolean {
	const inside = ({ x0, y0, x1, y1, rect, convex }: ClipBox) =>
		rect
			? points.every(
					([x, y]) =>
						x - reach >= x0 - tolerance &&
						y - reach >= y0 - tolerance &&
						x + reach <= x1 + tolerance &&
						y + reach <= y1 + tolerance,
				)
			: !!convex &&
				convex.every((a, index) => {
					const b = convex[(index + 1) % convex.length]!;
					const least = (reach - tolerance) * Math.hypot(b[0] - a[0], b[1] - a[1]);
					return points.every((point) => side(a, b, point) >= least);
				});
	let rest: ClipBox | undefined = clip;
	for (let depth = 0; rest; depth++) {
		if (!rest.both) return inside(rest);
		// A long chain of clips is left to the cut itself, which works it out once.
		if (depth > MAX_CHAIN || !inside(rest.both[1])) return false;
		rest = rest.both[0];
	}
	return false;
}

/** The clip after intersecting `clip` with a new clipping path. */
export function intersectClips(
	clip: ClipBox | undefined,
	next: ClipBox | undefined,
): ClipBox | undefined {
	if (!next) return clip;
	if (!clip) return next;
	const box = {
		x0: Math.max(clip.x0, next.x0),
		y0: Math.max(clip.y0, next.y0),
		x1: Math.min(clip.x1, next.x1),
		y1: Math.min(clip.y1, next.y1),
	};
	if (box.x1 <= box.x0 || box.y1 <= box.y0) return EMPTY;
	if (clip.rect && next.rect) return { ...box, rect: true };
	// A rectangle around the other region takes nothing from it.
	if (clip.rect && boxCovers(clip, next, 0.01)) return next;
	if (next.rect && boxCovers(next, clip, 0.01)) return clip;
	return { ...box, rect: false, both: [clip, next] };
}
