/**
 * PowerPoint keeps the drawing of its built-in layouts inside the diagram's frame. The engine can
 * let a shape reach past a small or narrow one (a picture placeholder sized by the width of a short
 * row), so a new drawing that does is scaled down into the frame as a whole. Every layout path
 * ends here (`smartart-relayout.ts`): Convert to SmartArt, an edit, a new layout pick and a save.
 *
 * @module smartart-fit-frame
 */
import { turnedBounds } from '../../../geometry/turned-rect';
import type { PptxSmartArtDrawingShape, TextSegment } from '../types';

/** What rounding and an outline may reach past the frame. */
const TOLERANCE = 3;

function scaledSegment(segment: TextSegment, scale: number): TextSegment {
	const { fontSize, paragraphSpacingBefore, paragraphSpacingAfter } = segment.style;
	return {
		...segment,
		style: {
			...segment.style,
			...(fontSize !== undefined && { fontSize: fontSize * scale }),
			...(paragraphSpacingBefore !== undefined && {
				paragraphSpacingBefore: paragraphSpacingBefore * scale,
			}),
			...(paragraphSpacingAfter !== undefined && {
				paragraphSpacingAfter: paragraphSpacingAfter * scale,
			}),
		},
	};
}

const SIZES = [
	'width',
	'height',
	'textFrameWidth',
	'textFrameHeight',
	'textInsetTop',
	'textInsetBottom',
	'textInsetLeft',
	'textInsetRight',
	'fontSize',
] as const;

/** `shapes` inside a `width` x `height` frame; the same array when they already are. */
export function fitSmartArtShapesToFrame(
	shapes: PptxSmartArtDrawingShape[],
	width: number,
	height: number,
): PptxSmartArtDrawingShape[] {
	if (!(width > 0) || !(height > 0) || shapes.length === 0) return shapes;
	const boxes = shapes.map((shape) => turnedBounds(shape, shape.rotation));
	const left = Math.min(...boxes.map((box) => box.x));
	const top = Math.min(...boxes.map((box) => box.y));
	const right = Math.max(...boxes.map((box) => box.x + box.width));
	const bottom = Math.max(...boxes.map((box) => box.y + box.height));
	if (
		left >= -TOLERANCE &&
		top >= -TOLERANCE &&
		right <= width + TOLERANCE &&
		bottom <= height + TOLERANCE
	) {
		return shapes;
	}
	const scale = Math.min(1, width / (right - left), height / (bottom - top));
	const dx = (width - (right - left) * scale) / 2 - left * scale;
	const dy = (height - (bottom - top) * scale) / 2 - top * scale;
	return shapes.map((shape) => {
		const fitted: PptxSmartArtDrawingShape = {
			...shape,
			x: shape.x * scale + dx,
			y: shape.y * scale + dy,
			...(shape.textFrameX !== undefined && { textFrameX: shape.textFrameX * scale + dx }),
			...(shape.textFrameY !== undefined && { textFrameY: shape.textFrameY * scale + dy }),
			...(shape.textSegments && {
				textSegments: shape.textSegments.map((segment) => scaledSegment(segment, scale)),
			}),
		};
		for (const key of SIZES) {
			const value = shape[key];
			if (value !== undefined) fitted[key] = value * scale;
		}
		return fitted;
	});
}
