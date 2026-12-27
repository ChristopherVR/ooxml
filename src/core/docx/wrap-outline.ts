// The wrap polygon of a Tight or Through drawing as it is shown. The file has its points as
// fractions of the drawing before it is flipped and turned, and they flip and turn with it (Word 16:
// the text beside a triangle at 30, 90 and 180 degrees, and flipped).
import type { Point } from '../geometry/element-transform';
import type { DrawingTransform } from './drawing-arrange';

type Box = Readonly<{ xPx: number; yPx: number; widthPx: number; heightPx: number }>;

/** `points` mirrored within the drawing. */
export function flippedPoints(
	points: readonly Point[],
	{ flipH, flipV }: DrawingTransform,
): Point[] {
	return points.map(({ x, y }) => ({ x: flipH ? 1 - x : x, y: flipV ? 1 - y : y }));
}

/** `points`, fractions of a box, where they are: turned clockwise by `degrees` about its centre. */
export function turnedPoints(box: Box, points: readonly Point[], degrees = 0): Point[] {
	if (!degrees)
		return points.map(({ x, y }) => ({
			x: box.xPx + x * box.widthPx,
			y: box.yPx + y * box.heightPx,
		}));
	const angle = (degrees * Math.PI) / 180;
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	return points.map((point) => {
		const dx = (point.x - 0.5) * box.widthPx;
		const dy = (point.y - 0.5) * box.heightPx;
		return {
			x: box.xPx + box.widthPx / 2 + dx * cos - dy * sin,
			y: box.yPx + box.heightPx / 2 + dx * sin + dy * cos,
		};
	});
}
