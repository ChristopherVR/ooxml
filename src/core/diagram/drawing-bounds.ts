import { labelTurn, normalTurn, turnedBounds } from '../geometry/turned-rect';
import type { DiagramDrawingShape } from './types';

/** Axis-aligned drawing bounds, in the same units as the supplied frames. */
export interface DiagramDrawingBounds {
	minX: number;
	minY: number;
	width: number;
	height: number;
}

type BoundedShape = Pick<DiagramDrawingShape, 'frame' | 'textFrame' | 'rotation' | 'textRotation'>;

/**
 * Fit cached shape and independent text rectangles where they stand on the
 * canvas: a text rectangle turned by the shape's turn and its own, a shape by
 * whole quarter turns only, which swap the sides of any geometry's box exactly.
 * The box around another turn is larger than what a round or pointed shape
 * paints, so that turn is left out, as are stroke and effects. Empty or
 * zero-area spans retain the unit fallback used by the PowerPoint renderer.
 */
export function computeDiagramDrawingBounds(shapes: Iterable<BoundedShape>): DiagramDrawingBounds {
	let minX = Infinity;
	let minY = Infinity;
	let maxX = -Infinity;
	let maxY = -Infinity;
	const cover = (box: BoundedShape['frame']): void => {
		if (box.x < minX) minX = box.x;
		if (box.y < minY) minY = box.y;
		if (box.x + box.width > maxX) maxX = box.x + box.width;
		if (box.y + box.height > maxY) maxY = box.y + box.height;
	};
	for (const { frame, textFrame, rotation = 0, textRotation } of shapes) {
		cover(normalTurn(rotation) % 90 === 0 ? turnedBounds(frame, rotation) : frame);
		if (textFrame) cover(turnedBounds(textFrame, labelTurn(rotation, textRotation)));
	}
	if (!Number.isFinite(minX)) return { minX: 0, minY: 0, width: 1, height: 1 };
	return { minX, minY, width: maxX - minX || 1, height: maxY - minY || 1 };
}
