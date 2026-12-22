/**
 * Format Shape > Fill of a loaded picture-filled shape.
 *
 * A `<p:sp>` whose `p:spPr` holds an `a:blipFill` opens as a picture element:
 * its tile and stretch offsets are the element's own picture fields, not
 * `shapeStyle.fillImageMode` / `fillImageLayout`. The Fill section reads and
 * writes a `ShapeStyle`, so {@link shapeFillStyleOf} shows it those fields and
 * {@link pictureShapeFillPatch} takes its edits back to them. Every binding's
 * Fill section reads the first; `formatEditPatch` applies the second.
 *
 * @module render/inspector/picture-shape-fill
 */
import type { PptxElement, PptxImageLayout, ShapeStyle } from 'ooxml-core/pptx';
import { hasShapeProperties, isImageLikeElement } from 'ooxml-core/pptx';

import { isImageTiled } from '../image-tiling';

const LAYOUT_KEYS = [
	'tileOffsetX',
	'tileOffsetY',
	'tileScaleX',
	'tileScaleY',
	'tileFlip',
	'tileAlignment',
	'fillRectLeft',
	'fillRectTop',
	'fillRectRight',
	'fillRectBottom',
] as const satisfies readonly (keyof PptxImageLayout)[];

type Bag = Record<string, unknown>;

/** Whether `element` is a shape filled with a picture that opened as a picture element. */
export function isPictureFilledShape(element: PptxElement): boolean {
	const raw = element.rawXml as Bag | undefined;
	return (
		isImageLikeElement(element) &&
		hasShapeProperties(element) &&
		element.shapeStyle?.fillMode === 'image' &&
		raw?.['p:nvSpPr'] !== undefined
	);
}

/** The style the Fill section edits: a picture-filled shape shows its own tile or stretch. */
export function shapeFillStyleOf(element: PptxElement): ShapeStyle | undefined {
	if (!hasShapeProperties(element)) {
		return undefined;
	}
	if (!isPictureFilledShape(element)) {
		return element.shapeStyle;
	}
	const source = element as unknown as Bag;
	const layout: Bag = {};
	for (const key of LAYOUT_KEYS) {
		if (source[key] !== undefined) {
			layout[key] = source[key];
		}
	}
	return {
		...element.shapeStyle,
		fillImageMode: isImageTiled(element) ? 'tile' : 'stretch',
		fillImageLayout: layout as PptxImageLayout,
	};
}

/**
 * Splits a style change on a picture-filled shape: `fields` sets its picture
 * placement (a field the new layout lacks is cleared), `style` is the rest.
 * `undefined` for any other element, or when the change leaves the placement.
 */
export function pictureShapeFillPatch(
	element: PptxElement,
	changes: Readonly<Bag>,
): { fields: Partial<PptxElement>; style: Bag } | undefined {
	if (!changes.fillImageLayout || !isPictureFilledShape(element)) {
		return undefined;
	}
	const { fillImageMode: _mode, fillImageLayout, ...style } = changes;
	const layout = fillImageLayout as PptxImageLayout;
	const fields: Bag = {};
	for (const key of LAYOUT_KEYS) {
		fields[key] = layout[key];
	}
	return { fields: fields as Partial<PptxElement>, style };
}
