/** PowerPoint adapter for the format-neutral cached drawing bounds. */
import { computeDiagramDrawingBounds, labelTurn } from 'ooxml-core/diagram';
import type { DiagramDrawingBounds } from 'ooxml-core/diagram';
import type { PptxSmartArtDrawingShape } from 'ooxml-core/pptx';

export type DrawingViewBox = DiagramDrawingBounds;

/** Preserve the per-field fallback of PowerPoint's independent text rectangle. */
function labelFrame(shape: PptxSmartArtDrawingShape) {
	const authored =
		shape.textFrameX !== undefined ||
		shape.textFrameY !== undefined ||
		shape.textFrameWidth !== undefined ||
		shape.textFrameHeight !== undefined;
	// Words without a frame of their own are drawn upright in the shape's box, turned or not.
	if (!authored && !shape.text?.trim()) return {};
	return {
		textFrame: {
			x: shape.textFrameX ?? shape.x,
			y: shape.textFrameY ?? shape.y,
			width: shape.textFrameWidth ?? shape.width,
			height: shape.textFrameHeight ?? shape.height,
		},
		// The turn is the one on the canvas; the bounds take it relative to the shape's.
		textRotation: labelTurn(authored ? shape.textFrameRotation : 0, -(shape.rotation ?? 0)) ?? 0,
	};
}

/** The box a cached drawing is fitted by, with turned shapes and labels where they stand. */
export function computeDrawingViewBox(shapes: readonly PptxSmartArtDrawingShape[]): DrawingViewBox {
	return computeDiagramDrawingBounds(
		shapes.map((shape) => ({
			frame: shape,
			...(shape.rotation !== undefined && { rotation: shape.rotation }),
			...labelFrame(shape),
		})),
	);
}
