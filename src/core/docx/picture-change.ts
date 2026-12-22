// Word's Picture Format > Change Picture: the picture's image is swapped and everything else about
// the drawing stays (position, wrapping, effects, border, shape, alt text, hyperlink, caption).
//
// Public sources: Microsoft's "Replace or delete a picture in Microsoft Office" support article
// describes Change Picture as replacing the image while the picture keeps its formatting, and
// "Use image drop zones" says the new picture takes the placeholder's size and formatting. Neither
// states what happens to the size when the new aspect ratio differs, so this follows the
// observable rule: the frame (the box the picture shows in) is the limit, the aspect ratio of the
// new image is kept, and a crop (fractions of the old image, meaningless for a new one) is
// cleared unless the new image has the old one's proportions.
import { pictureCropOf, uncroppedPictureSize } from './picture-crop-edit';
import type { InlineImage } from './inline-model';
import type { PictureLayerSettings } from '../drawingml/picture-layer';
import { withoutPictureLayer } from '../drawingml/picture-layer-write';

/** The image Change Picture brings in: its new part and its natural size in CSS pixels. */
export interface ReplacementPicture {
	partName: string;
	contentType: string;
	/** An SVG original whose raster fallback is `partName`. */
	svgPartName?: string;
	/** The natural size of the new image; 0 when the host could not measure it. */
	widthPx: number;
	heightPx: number;
}

/** Aspect ratios this close count as the same picture shape (a recompressed copy, a new crop). */
const SAME_ASPECT = 0.01;

/**
 * Whether the image of a picture can be replaced and saved: a picture drawn with DrawingML, an
 * online video's poster included. Legacy VML pictures, signature lines, watermarks, ink, charts,
 * shapes and the previews of embedded objects and 3-D models have no image of their own to change.
 */
export function canReplacePictureImage(image: InlineImage): boolean {
	return Boolean(
		image.partName &&
		!image.vmlFloat &&
		!image.vmlPicture &&
		!image.payload &&
		!image.shape &&
		!image.unsupported &&
		!image.ink &&
		!image.legacyInk &&
		!image.watermark &&
		!image.pictureWatermark &&
		!image.signatureLine,
	);
}

/** What marks `image` as read from its present part, for a copy of it that shows another one. */
export const pictureSourceMark = ({
	relId,
	partName,
	sourcePartName = relId ? partName : undefined,
}: Pick<InlineImage, 'relId' | 'partName' | 'sourcePartName'>): { sourcePartName?: string } =>
	sourcePartName ? { sourcePartName } : {};

/** `fill` without the untouched image a baked look was made from (`a14:imgProps`). */
export function withoutLayer(
	fill: NonNullable<InlineImage['pictureFill']>,
): NonNullable<InlineImage['pictureFill']> {
	const { layer: _layer, ...rest } = fill;
	return rest.effects ? { ...rest, effects: withoutPictureLayer(rest.effects) } : rest;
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

/**
 * A copy of `image` showing `next`. It keeps its relationship id and the part it was read with,
 * which is how the save finds the drawing to patch; the writer gives it a relationship of its own
 * to the new part, so other pictures that share the old part keep it.
 */
export function replacePictureImage(image: InlineImage, next: ReplacementPicture): InlineImage {
	if (image.vmlFloat || image.vmlPicture)
		throw new Error('This edit is unavailable for legacy VML pictures.');
	if (!image.pictureFill || !canReplacePictureImage(image))
		throw new Error('Only a picture can be changed.');
	const { svgPartName: _old, ...rest } = image;
	const measured = next.widthPx > 0 && next.heightPx > 0;
	const whole = uncroppedPictureSize(image);
	const cropped = Object.values(pictureCropOf(image)).some((side) => side !== 0);
	const sameShape =
		!measured ||
		Math.abs(next.widthPx / next.heightPx / (whole.widthPx / Math.max(1e-9, whole.heightPx)) - 1) <
			SAME_ASPECT;
	let { widthPx, heightPx } = image;
	// The untouched image kept beside the old one is not the new image's.
	let pictureFill = withoutLayer(image.pictureFill);
	if (!sameShape) {
		const scale = Math.min(image.widthPx / next.widthPx, image.heightPx / next.heightPx);
		widthPx = Math.max(1, next.widthPx * scale);
		heightPx = Math.max(1, next.heightPx * scale);
		if (cropped) {
			const { crop: _crop, ...fill } = pictureFill;
			pictureFill = fill;
		}
	}
	return {
		...rest,
		...pictureSourceMark(image),
		partName: next.partName,
		contentType: next.contentType,
		...(next.svgPartName ? { svgPartName: next.svgPartName } : {}),
		widthPx,
		heightPx,
		pictureFill,
	};
}
