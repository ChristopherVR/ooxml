// The wrap points of a Tight or Through picture as Edit Wrap Points changes them: corners of the
// outline text follows, as fractions of the picture's size, without the one that closes it again.
import type { DrawingTransform, PicturePlacement } from 'ooxml-core/docx';
import { flippedPoints, turnedPoints } from 'ooxml-core/docx/ui';

export interface WrapPoint {
	x: number;
	y: number;
}
type Box = Readonly<{ xPx: number; yPx: number; widthPx: number; heightPx: number }>;

/** An outline needs a triangle. */
export const MIN_WRAP_POINTS = 3;
/** How far outside the picture a point can go, in sizes of the picture. */
const REACH = 4;
/** Word's clear space beside a picture without a distance of its own: 1/8 inch. */
const SIDE_PX = 12;

const same = (a: WrapPoint | undefined, b: WrapPoint | undefined) =>
	Boolean(a && b && a.x === b.x && a.y === b.y);

/** The points of `placement`, or its corners; they flip and turn with the drawing. */
export function wrapPointsOf(placement: PicturePlacement | undefined): WrapPoint[] {
	const authored = placement?.wrapPolygon?.vertices;
	if (!authored?.length)
		return [
			{ x: 0, y: 0 },
			{ x: 0, y: 1 },
			{ x: 1, y: 1 },
			{ x: 1, y: 0 },
		];
	const points = authored.map(({ x, y }) => ({ x, y }));
	if (points.length > MIN_WRAP_POINTS && same(points[0], points.at(-1))) points.pop();
	return points;
}

/** Where `points` are on the screen, for a drawing at `box` with `transform`. */
export const shownPoints = (box: Box, points: readonly WrapPoint[], transform: DrawingTransform) =>
	turnedPoints(box, flippedPoints(points, transform), transform.rotation);

/** The point of the outline that is at `at` on the screen. */
export function pointAt(box: Box, at: WrapPoint, transform: DrawingTransform): WrapPoint {
	const part = { x: (at.x - box.xPx) / box.widthPx, y: (at.y - box.yPx) / box.heightPx };
	const [back] = turnedPoints(box, [part], -(transform.rotation ?? 0));
	const x = (back!.x - box.xPx) / box.widthPx;
	const y = (back!.y - box.yPx) / box.heightPx;
	return flippedPoints([{ x, y }], transform)[0]!;
}

/** `placement` with the outline `points`, closed as Word writes it. */
export function withWrapPoints(
	placement: PicturePlacement,
	points: readonly WrapPoint[],
): PicturePlacement {
	const { wrapPolygon, wrapSidesPx: sides, effectExtentPx: effects } = placement;
	return {
		...placement,
		wrapPolygon: {
			vertices: [...points, points[0]!],
			// `wrapSidesPx` has the room of the picture's effects in it, which an outline does not.
			leftPx: wrapPolygon?.leftPx ?? (sides ? sides.left - (effects?.left ?? 0) : SIDE_PX),
			rightPx: wrapPolygon?.rightPx ?? (sides ? sides.right - (effects?.right ?? 0) : SIDE_PX),
		},
	};
}

/** In the file's units, 1/21600 of the picture, so that what is shown is what is saved. */
const snap = (value: number) =>
	Math.round(Math.min(1 + REACH, Math.max(-REACH, value)) * 21600) / 21600;

export function moveWrapPoint(
	points: readonly WrapPoint[],
	index: number,
	to: WrapPoint,
): WrapPoint[] {
	return points.map((point, at) => (at === index ? { x: snap(to.x), y: snap(to.y) } : point));
}

/** A point at `at`, or halfway to the next one, after the point `index`. */
export function addWrapPoint(
	points: readonly WrapPoint[],
	index: number,
	at?: WrapPoint,
): WrapPoint[] {
	const from = points[index]!;
	const to = points[(index + 1) % points.length]!;
	const { x, y } = at ?? { x: (from.x + to.x) / 2, y: (from.y + to.y) / 2 };
	return [...points.slice(0, index + 1), { x: snap(x), y: snap(y) }, ...points.slice(index + 1)];
}

/** `points` without the point `index`; the last three stay. */
export function removeWrapPoint(points: readonly WrapPoint[], index: number): WrapPoint[] {
	return points.length > MIN_WRAP_POINTS ? points.filter((_, at) => at !== index) : [...points];
}

/** The line, by the point it starts from, that is nearest to `at`. */
export function nearestWrapLine(
	points: readonly WrapPoint[],
	at: WrapPoint,
	{ widthPx: width, heightPx: height }: Box,
): number {
	let nearest = 0;
	let least = Infinity;
	points.forEach((from, index) => {
		const to = points[(index + 1) % points.length]!;
		const [dx, dy] = [(to.x - from.x) * width, (to.y - from.y) * height];
		const [px, py] = [(at.x - from.x) * width, (at.y - from.y) * height];
		const along = Math.min(1, Math.max(0, (px * dx + py * dy) / (dx * dx + dy * dy || 1)));
		const distance = Math.hypot(px - along * dx, py - along * dy);
		if (distance < least) [nearest, least] = [index, distance];
	});
	return nearest;
}
