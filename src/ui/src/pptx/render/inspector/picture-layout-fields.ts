/**
 * How a picture element fills its frame: the tile and stretch offset fields a shape's picture fill
 * has in its Fill section (`SHAPE_PICTURE_FILL_FIELDS`), for the picture itself. They stand under
 * the crop in the Picture section, because a picture's Fill section is the area behind it.
 *
 * @module render/inspector/picture-layout-fields
 */
import type { PptxElement, PptxImageLayout, ShapeStyle } from 'ooxml-core/pptx';
import { isImageLikeElement } from 'ooxml-core/pptx';

import type { FormatChange } from './format-change';
import type { PictureSection } from './picture-fields';
import {
	isPictureFilledShape,
	PICTURE_LAYOUT_KEYS,
	pictureLayoutFields,
	pictureLayoutStyle,
} from './picture-shape-fill';
import {
	DEFAULT_PICTURE_TILE,
	pictureFillModeChange,
	SHAPE_PICTURE_FILL_FIELDS,
} from './shape-fill-picture-fields';

/** The picture as the shape fill fields see it. */
const styleOf = (element: PptxElement): ShapeStyle => ({
	fillMode: 'image',
	...pictureLayoutStyle(element),
});

/** Whether the fields are about `element`: a picture-filled shape has them in its Fill section. */
const placesItself = (element: PptxElement): boolean =>
	isImageLikeElement(element) && !isPictureFilledShape(element);

/** The picture's tile or stretch (untitled: its first field names it). */
export const PICTURE_LAYOUT_SECTION: PictureSection = {
	id: 'pictureLayout',
	fields: SHAPE_PICTURE_FILL_FIELDS.map(
		({ id, kind, labelKey, min, max, step, unit, decimals, wide, options, ...field }) => ({
			id,
			kind,
			labelKey,
			min,
			max,
			step,
			unit,
			decimals,
			wide,
			options,
			testId: field.testId?.replace('fill-', 'picture-'),
			visibleWhen: (element) =>
				placesItself(element) && (field.visibleWhen?.(styleOf(element)) ?? true),
			read: (element) => field.read(styleOf(element)),
			write: (element, value) =>
				placesItself(element)
					? pictureLayoutFields({
							...pictureLayoutStyle(element),
							...field.write(styleOf(element), value),
						})
					: {},
		}),
	),
};

/** The placement as a section list, what a generic renderer takes. */
export const PICTURE_LAYOUT_SECTIONS: readonly PictureSection[] = [PICTURE_LAYOUT_SECTION];

/** A field as the pane shows it: one the picture leaves out has its default. */
const shown = (layout: PptxImageLayout | undefined, key: keyof PptxImageLayout) =>
	layout?.[key] ?? DEFAULT_PICTURE_TILE[key] ?? 0;

/** What `patch` did to the placement of the picture `primary`, for the rest of a selection. */
export function pictureLayoutChange(
	primary: PptxElement,
	patch: Partial<PptxElement>,
): FormatChange['pictureLayout'] {
	const before = pictureLayoutStyle(primary);
	const after = pictureLayoutStyle({ ...primary, ...patch } as PptxElement);
	const mode = after.fillImageMode === 'tile' ? 'tile' : 'stretch';
	if (mode !== before.fillImageMode) {
		return { mode };
	}
	const fields = Object.fromEntries(
		PICTURE_LAYOUT_KEYS.filter(
			(key) => shown(after.fillImageLayout, key) !== shown(before.fillImageLayout, key),
		).map((key) => [key, after.fillImageLayout?.[key]]),
	) as PptxImageLayout;
	return Object.keys(fields).length > 0 ? { mode, fields } : undefined;
}

/**
 * The same change on another picture: a switch starts from what that picture has, and an offset or
 * a scale has no place in a picture of the other mode.
 */
export function pictureLayoutPatch(
	element: PptxElement,
	{ mode, fields }: NonNullable<FormatChange['pictureLayout']>,
): Partial<PptxElement> {
	const own = styleOf(element);
	if (!fields) {
		return own.fillImageMode === mode ? {} : pictureLayoutFields(pictureFillModeChange(own, mode));
	}
	return own.fillImageMode === mode
		? pictureLayoutFields({ ...own, fillImageLayout: { ...own.fillImageLayout, ...fields } })
		: {};
}
