// Changing a Word picture's look and the pictures of whole stories, for the dialogs that do it. Its
// own entry (`ooxml-core/docx/picture-look-edit`), loaded with the first of them.
import type { PictureLayerSettings } from '../../drawingml/picture-layer';
import { recolorPictureEffects, type PictureRecolor } from '../../drawingml/picture-recolor';
import type { InlineImage } from '../inline-model';
import { canReplacePictureImage, pictureSourceMark, withoutLayer } from '../picture-change';
import { applyPictureEffectPreset, type PictureEffectSlot } from '../picture-effect-presets';
import { formatPicture, reserveBorder, type PictureFormatEdit } from '../picture-format';

export { rasterPhysicalHeightPt } from '../numbering-picture';
export {
	PICTURE_EFFECT_PRESETS,
	pictureEffectPresetOf,
	type PictureEffectSlot,
} from '../picture-effect-presets';
export { mapStoryPictures, storyPictures, writableTextBox } from '../story-pictures';

export type PictureLookEdit =
	| PictureFormatEdit
	| { key: 'recolor'; value: PictureRecolor }
	/** One preset of the Picture Effects menus, or `none` for that effect alone. */
	| { key: 'effectPreset'; slot: PictureEffectSlot; value: string };

/** `formatPicture` with every choice of the Recolor and Picture Effects galleries. */
export function formatPictureLook(before: InlineImage, edit: PictureLookEdit): InlineImage {
	if (edit.key !== 'recolor' && edit.key !== 'effectPreset') return formatPicture(before, edit);
	if (before.vmlPicture || before.vmlFloat || !before.pictureFill)
		throw new Error('Picture formatting requires a DrawingML picture.');
	const image = { ...before };
	const fill = before.pictureFill;
	if (edit.key === 'recolor')
		image.pictureFill = { ...fill, effects: recolorPictureEffects(fill.effects ?? [], edit.value) };
	else applyPictureEffectPreset(image, edit.slot, edit.value);
	reserveBorder(image, before);
	return image;
}

/**
 * A copy of `image` showing `next`, an image that `settings` were drawn into: the same picture in
 * every other way. `original` is the untouched image, kept with the settings so they can change.
 */
export function bakePictureLook(
	image: InlineImage,
	next: { partName: string; contentType: string },
	original: { partName: string; contentType: string },
	settings: PictureLayerSettings,
): InlineImage {
	if (!image.pictureFill || image.svgPartName || !canReplacePictureImage(image))
		throw new Error('Only a picture can be changed.');
	return {
		...image,
		...pictureSourceMark(image),
		partName: next.partName,
		contentType: next.contentType,
		pictureFill: {
			...withoutLayer(image.pictureFill),
			...(next.partName !== original.partName && {
				layer: { ...settings, partName: original.partName, contentType: original.contentType },
			}),
		},
	};
}
