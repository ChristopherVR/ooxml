/**
 * The presentation style label a laid-out SmartArt shape element was built
 * from, carried from the layout bridge (`smartart-interpreter-drawing-bridge`)
 * to the drawing-shape conversion (`smartArtElementsToDrawingShapes`) without
 * widening the public `PptxElement` type. Keyed weakly by the element object,
 * so it lives exactly as long as the transient decompose output does.
 *
 * @module smartart-element-style-label
 */

import type { RenderedNodeIdentity } from '../../../diagram/layout/smartart-layout-types';
import type { PptxElement, PptxSmartArtDrawingShape } from '../types';

/** Where a label is laid out on the slide, with the insets its text body has inside that box. */
export type LabelFrame = NonNullable<RenderedNodeIdentity['textFrame']> & {
	insets?: { left: number; top: number; right: number; bottom: number };
};

const styleLabels = new WeakMap<PptxElement, string>();
const connectors = new WeakMap<PptxElement, NonNullable<PptxSmartArtDrawingShape['connector']>>();
const presentations = new WeakMap<PptxElement, NonNullable<RenderedNodeIdentity['presents']>>();
const textFrames = new WeakMap<PptxElement, LabelFrame>();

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

/** Record that `element` is a connector line, and what it joins. */
export function tagSmartArtElementConnector(
	element: PptxElement,
	link: NonNullable<PptxSmartArtDrawingShape['connector']>,
): void {
	connectors.set(element, link);
}

/** The connector link recorded for `element`, if it is a line. */
export function smartArtElementConnector(
	element: PptxElement,
): PptxSmartArtDrawingShape['connector'] {
	return connectors.get(element);
}

/** Record the box `element`'s label was laid out in, on the slide, when it is not the shape's. */
export function tagSmartArtElementTextFrame(element: PptxElement, frame: LabelFrame): void {
	textFrames.set(element, frame);
}

/** The label's own box recorded for `element`, if any. */
export function smartArtElementTextFrame(element: PptxElement): LabelFrame | undefined {
	return textFrames.get(element);
}

/** Record the data point and layout node `element` was laid out for. */
export function tagSmartArtElementPresentation(
	element: PptxElement,
	presents: RenderedNodeIdentity['presents'],
): void {
	if (presents) presentations.set(element, presents);
}

/** The data point and layout node recorded for `element`, if any. */
export function smartArtElementPresentation(
	element: PptxElement,
): RenderedNodeIdentity['presents'] {
	return presentations.get(element);
}
