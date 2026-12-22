/**
 * Format Shape > Fill of a loaded picture-filled shape.
 *
 * A `<p:sp>` whose `p:spPr` holds an `a:blipFill` opens as a picture element:
 * its tile and stretch offsets are the element's own picture fields, not
 * `shapeStyle.fillImageMode` / `fillImageLayout`. The Fill section reads and
 * writes a `ShapeStyle`, so {@link shapeFillStyleOf} shows it those fields and
 * {@link pictureShapeFillPatch} takes its edits back to them, a newly chosen
 * picture included. Every binding's Fill section reads the first;
 * `formatEditPatch` applies the second.
 *
 * @module render/inspector/picture-shape-fill
 */
import type { PptxElement, PptxImageLayout, ShapeStyle } from 'ooxml-core/pptx';
import { hasShapeProperties, isImageLikeElement, replacePicturePatch } from 'ooxml-core/pptx';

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

/** A chosen file. An address cannot be saved into the deck, so it never replaces a loaded picture. */
const isPictureFile = (url: unknown): url is string =>
	typeof url === 'string' && /^data:image\//i.test(url);

/**
 * The fields that swap the picture of `element`, keeping its crop, placement and effects. What the
 * file says about the old bitmap goes: the original it was edited from, the effects already drawn
 * into it, and the background removed from it.
 */
function replacedPictureFields(element: PptxElement, url: string): Bag {
	const fields: Bag = { ...replacePicturePatch(url) };
	const effects = isImageLikeElement(element) ? element.imageEffects : undefined;
	if (effects) {
		const {
			artisticPrerenderedEffect: _artistic,
			prerenderedCorrections: _corrections,
			originalImageRelId: _original,
			backgroundRemoval: _removal,
			...kept
		} = effects;
		fields.imageEffects = Object.keys(kept).length > 0 ? kept : undefined;
	}
	return fields;
}

/**
 * Splits a style change on a picture-filled shape: `fields` sets its picture and
 * the picture's placement (a field the new layout lacks is cleared), `style` is
 * the rest. `undefined` for any other element, or when the change leaves both.
 */
export function pictureShapeFillPatch(
	element: PptxElement,
	changes: Readonly<Bag>,
): { fields: Partial<PptxElement>; style: Bag } | undefined {
	const replaces = isPictureFile(changes.fillImageUrl);
	if ((!changes.fillImageLayout && !replaces) || !isPictureFilledShape(element)) {
		return undefined;
	}
	const { fillImageMode: _mode, fillImageLayout, ...rest } = changes;
	const style: Bag = { ...rest };
	const fields: Bag = {};
	if (fillImageLayout) {
		const layout = fillImageLayout as PptxImageLayout;
		for (const key of LAYOUT_KEYS) {
			fields[key] = layout[key];
		}
		// A room drops cleared fields. The inset still tells a picture that was stretched from one
		// whose tile an older version did not read, which is saved as the file has it.
		if (_mode === 'stretch' && LAYOUT_KEYS.every((key) => fields[key] === undefined)) {
			fields.fillRectLeft = 0;
		}
	}
	if (replaces) {
		Object.assign(fields, replacedPictureFields(element, changes.fillImageUrl as string));
		// The picture is the element's own; a style naming one as well would disagree with it.
		style.fillImageUrl = undefined;
	}
	return { fields: fields as Partial<PptxElement>, style };
}
