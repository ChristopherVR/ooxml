// The geometry of Draw Table and the Eraser: which cells a straight line drawn over a table runs
// through, and which cell sides lie along it. Boxes and positions are in screen pixels.

export interface Box {
	left: number;
	top: number;
	right: number;
	bottom: number;
}

export type LineDirection = 'vertical' | 'horizontal';
export type BoxSide = 'top' | 'bottom' | 'left' | 'right';

/** A straight line at `at` across the drag, running from `from` to `to` along it. */
export interface StraightLine {
	direction: LineDirection;
	at: number;
	from: number;
	to: number;
}

/** The straight line a drag draws: along its longer direction, midway between its ends. */
export function lineOfDrag(
	start: { x: number; y: number },
	end: { x: number; y: number },
): StraightLine {
	const vertical = Math.abs(end.y - start.y) > Math.abs(end.x - start.x);
	const [a, b] = vertical ? [start.y, end.y] : [start.x, end.x];
	return {
		direction: vertical ? 'vertical' : 'horizontal',
		at: vertical ? (start.x + end.x) / 2 : (start.y + end.y) / 2,
		from: Math.min(a, b),
		to: Math.max(a, b),
	};
}

/** The part of a box's extent (0 to 1) along the line's direction that the line covers. */
function covered(box: Box, { direction, from, to }: StraightLine): number {
	const [start, end] = direction === 'vertical' ? [box.top, box.bottom] : [box.left, box.right];
	const length = end - start;
	return length > 0 ? Math.max(0, Math.min(end, to) - Math.max(start, from)) / length : 0;
}

/** A line runs through a cell when it covers at least half of it. */
const reaches = (box: Box, line: StraightLine): boolean => covered(box, line) >= 0.5;

/** The indexes of the boxes `line` runs through. */
export function boxesCrossed(boxes: readonly Box[], line: StraightLine): number[] {
	return boxes.flatMap((box, index) => {
		const [low, high] =
			line.direction === 'vertical' ? [box.left, box.right] : [box.top, box.bottom];
		return low < line.at && line.at < high && reaches(box, line) ? [index] : [];
	});
}

/** The box sides within `tolerance` pixels of `line` that it covers at least half of. */
export function sidesAlong(
	boxes: readonly Box[],
	line: StraightLine,
	tolerance: number,
): { index: number; side: BoxSide }[] {
	const sides: BoxSide[] = line.direction === 'vertical' ? ['left', 'right'] : ['top', 'bottom'];
	return boxes.flatMap((box, index) =>
		reaches(box, line)
			? sides
					.filter((side) => Math.abs(box[side] - line.at) <= tolerance)
					.map((side) => ({ index, side }))
			: [],
	);
}

/** The box side nearest a point, and how far away it is. */
export function nearestSide(box: Box, x: number, y: number): { side: BoxSide; distance: number } {
	const sides: { side: BoxSide; distance: number }[] = [
		{ side: 'top', distance: Math.abs(y - box.top) },
		{ side: 'bottom', distance: Math.abs(box.bottom - y) },
		{ side: 'left', distance: Math.abs(x - box.left) },
		{ side: 'right', distance: Math.abs(box.right - x) },
	];
	return sides.reduce((best, side) => (side.distance < best.distance ? side : best));
}

/** The smallest box around `boxes`. */
export const unionOf = (boxes: readonly Box[]): Box => ({
	left: Math.min(...boxes.map((box) => box.left)),
	top: Math.min(...boxes.map((box) => box.top)),
	right: Math.max(...boxes.map((box) => box.right)),
	bottom: Math.max(...boxes.map((box) => box.bottom)),
});
