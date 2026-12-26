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
import { isObjectUrl } from 'ooxml-core/opc';
import type { PptxElement, PptxImageLayout, ShapeStyle } from 'ooxml-core/pptx';
import { hasShapeProperties, isImageLikeElement, replacePicturePatch } from 'ooxml-core/pptx';

import { isImageTiled } from '../image-tiling';
import type { PictureFill } from './format-change';

/** The fields of a picture element that place its bitmap: the tile's and the stretch insets. */
export const PICTURE_LAYOUT_KEYS = [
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
	return isPictureFilledShape(element)
		? { ...element.shapeStyle, ...pictureLayoutStyle(element) }
		: element.shapeStyle;
}

/** The tile or stretch of a picture element, as the style of a picture fill says it. */
export function pictureLayoutStyle(
	element: PptxElement,
): Pick<ShapeStyle, 'fillImageMode' | 'fillImageLayout'> {
	const source = element as unknown as Bag;
	const layout: Bag = {};
	for (const key of PICTURE_LAYOUT_KEYS) {
		if (source[key] !== undefined) {
			layout[key] = source[key];
		}
	}
	return {
		fillImageMode: isImageTiled(element) ? 'tile' : 'stretch',
		fillImageLayout: layout as PptxImageLayout,
	};
}

/** The other way round: the picture fields of a style's placement; one it lacks is cleared. */
export function pictureLayoutFields({
	fillImageMode,
	fillImageLayout,
}: Pick<ShapeStyle, 'fillImageMode' | 'fillImageLayout'>): Partial<PptxElement> {
	const fields: Bag = {};
	for (const key of PICTURE_LAYOUT_KEYS) {
		fields[key] = fillImageLayout?.[key];
	}
	// A room drops cleared fields. The inset still tells a picture that was stretched from one
	// whose tile an older version did not read, which is saved as the file has it.
	if (
		fillImageMode === 'stretch' &&
		PICTURE_LAYOUT_KEYS.every((key) => fields[key] === undefined)
	) {
		fields.fillRectLeft = 0;
	}
	return fields as Partial<PptxElement>;
}

/**
 * A chosen file, or a picture loaded with the deck, which is saved as the part it came from. A web
 * address cannot be saved into the deck, so it never replaces a loaded picture.
 */
const isPictureFile = (url: unknown): url is string =>
	typeof url === 'string' && (/^data:image\//i.test(url) || isObjectUrl(url));

/**
 * The picture that fills `element`, its own or that of its style, where another shape can have it
 * too. Undefined for a picture at a web address, or one that has not loaded.
 */
export function pictureFillOf(element: PptxElement): PictureFill | undefined {
	const style = shapeFillStyleOf(element);
	const url =
		isPictureFilledShape(element) && isImageLikeElement(element)
			? element.imageData
			: style?.fillImageUrl;
	// An inset of 0 is none.
	const layout = Object.entries(style?.fillImageLayout ?? {}).filter(
		([key, value]) => value !== undefined && !(value === 0 && key.startsWith('fillRect')),
	);
	return style?.fillMode === 'image' && isPictureFile(url)
		? {
				fillImageUrl: url,
				fillImageMode: style.fillImageMode ?? 'stretch',
				fillImageLayout: Object.fromEntries(layout),
				fillImageRotWithShape: style.fillImageRotWithShape,
			}
		: undefined;
}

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
	const { fillImageMode, fillImageLayout, ...rest } = changes as Partial<ShapeStyle>;
	const style: Bag = { ...rest };
	const fields: Bag = fillImageLayout
		? { ...pictureLayoutFields({ fillImageMode, fillImageLayout }) }
		: {};
	if (replaces) {
		Object.assign(fields, replacedPictureFields(element, changes.fillImageUrl as string));
		// The picture is the element's own; a style naming one as well would disagree with it.
		style.fillImageUrl = undefined;
	}
	return { fields: fields as Partial<PptxElement>, style };
}
