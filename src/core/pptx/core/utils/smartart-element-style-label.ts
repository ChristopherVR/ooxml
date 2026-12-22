/**
 * The presentation style label a laid-out SmartArt shape element was built
 * from, carried from the layout bridge (`smartart-interpreter-drawing-bridge`)
 * to the drawing-shape conversion (`smartArtElementsToDrawingShapes`) without
 * widening the public `PptxElement` type. Keyed weakly by the element object,
 * so it lives exactly as long as the transient decompose output does.
 *
 * @module smartart-element-style-label
 */

import type { LayoutRect } from '../../../diagram/layout/smartart-layout-types';
import type { PptxElement } from '../types';

const styleLabels = new WeakMap<PptxElement, string>();
const textFrames = new WeakMap<PptxElement, LayoutRect>();

/** Record `label` as the style label `element` was laid out with. */
export function tagSmartArtElementStyleLabel(
	element: PptxElement,
	label: string | undefined,
): PptxElement {
	if (label) {
		styleLabels.set(element, label);
	}
	return element;
}

/** The style label recorded for `element`, if any. */
export function smartArtElementStyleLabel(element: PptxElement): string | undefined {
	return styleLabels.get(element);
}

/** Record the box `element`'s label was laid out in, on the slide, when it is not the shape's. */
export function tagSmartArtElementTextFrame(element: PptxElement, frame: LayoutRect): void {
	textFrames.set(element, frame);
}

/** The label's own box recorded for `element`, if any. */
export function smartArtElementTextFrame(element: PptxElement): LayoutRect | undefined {
	return textFrames.get(element);
}
