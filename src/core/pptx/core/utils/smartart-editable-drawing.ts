/**
 * The drawing shapes a shape command of SmartArt Format changes.
 *
 * A diagram inserted here, or read without a cached drawing, has none until it is saved; the
 * layout engine then makes the ones the save would write, so an edit of them is what gets saved.
 *
 * @module pptx/utils/smartart-editable-drawing
 */

import type { PptxSmartArtData, PptxSmartArtDrawingShape } from '../types';
import { relayoutSmartArt } from './smartart-relayout';

const laidOut = new WeakMap<PptxSmartArtData, Map<string, PptxSmartArtDrawingShape[]>>();

/**
 * The diagram's drawing shapes, laid out at `width` by `height` pixels when it has none. Empty for
 * a diagram of a file without a drawing part: a save has nowhere to keep an edited shape.
 */
export function editableSmartArtShapes(
	data: PptxSmartArtData,
	width: number,
	height: number,
): PptxSmartArtDrawingShape[] {
	if (data.drawingShapes?.length) return data.drawingShapes;
	if (data.dataRelId && !data.drawingRelId) return [];
	const size = `${width}x${height}`;
	let sizes = laidOut.get(data);
	if (!sizes) laidOut.set(data, (sizes = new Map()));
	let shapes = sizes.get(size);
	if (!shapes)
		sizes.set(size, (shapes = relayoutSmartArt(data, width, height, data.pictureScheme)));
	return shapes;
}
