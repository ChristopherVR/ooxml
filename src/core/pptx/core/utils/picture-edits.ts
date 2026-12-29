import type {
	PptxBackgroundRemoval,
	PptxElement,
	PptxImageLikeElement,
	ShapeStyle,
} from '../types';

/** Replace only the raster and its SVG/source associations. */
export function replacePicturePatch(imageData: string): Partial<PptxImageLikeElement> {
	return {
		imageData,
		imagePath: undefined,
		imageDataEdited: true,
		svgData: undefined,
		svgPath: undefined,
		originalPicturePath: undefined,
		originalPictureData: undefined,
		imageSourceData: undefined,
	};
}

export function removePictureBackgroundPatch(
	picture: PptxImageLikeElement,
	imageData: string,
	originalPictureData: string,
	removal: PptxBackgroundRemoval,
): Partial<PptxImageLikeElement> {
	return {
		...replacePicturePatch(imageData),
		originalPictureData,
		imageEffects: { ...picture.imageEffects, backgroundRemoval: removal },
	};
}

export function clearPictureCrop(): Partial<PptxImageLikeElement> {
	return { cropLeft: 0, cropRight: 0, cropTop: 0, cropBottom: 0 };
}

/** Retain the position and frame unless the caller supplies the source pixel dimensions. */
export function resetPicturePatch(
	picture: PptxImageLikeElement,
	options: { original?: string; size?: { width: number; height: number } } = {},
): Partial<PptxImageLikeElement> {
	return {
		...(options.original ? replacePicturePatch(options.original) : {}),
		...options.size,
		...clearPictureCrop(),
		imageEffects: undefined,
		shapeStyle: {
			styleMatrixReset: true,
			effectListXml: {},
			fillMode: 'none',
			strokeFillMode: 'none',
			strokeWidth: 0,
			strokeColor: 'transparent',
		},
		...(picture.cropShape && picture.cropShape !== 'none'
			? { cropShape: 'none', shapeType: 'rect', shapeAdjustments: undefined }
			: {}),
	};
}

/**
 * Where Change Picture puts a picture of natural size `size`, as PowerPoint 16 does
 * (`PictureChangeFromClipboard`): an uncropped picture keeps the new one's shape, as large as fits
 * the old frame and centred in it; a cropped one keeps the frame, and the new picture fills it,
 * cropped evenly at both ends.
 */
export function changedPictureFrame(
	picture: PptxImageLikeElement,
	size: { width: number; height: number },
): Partial<PptxImageLikeElement> {
	const { x, y, width, height } = picture;
	if (!(width > 0 && height > 0 && size.width > 0 && size.height > 0)) return {};
	const frame = width / height;
	const next = size.width / size.height;
	const same = Math.abs(next / frame - 1) < 1e-3;
	const { cropLeft, cropTop, cropRight, cropBottom } = picture;
	if ([cropLeft, cropTop, cropRight, cropBottom].some(Boolean)) {
		const across = !same && next > frame ? (1 - frame / next) / 2 : 0;
		const down = !same && next < frame ? (1 - next / frame) / 2 : 0;
		return { cropLeft: across, cropRight: across, cropTop: down, cropBottom: down };
	}
	if (same) return {};
	const fitted = next > frame ? { width, height: width / next } : { width: height * next, height };
	return { x: x + (width - fitted.width) / 2, y: y + (height - fitted.height) / 2, ...fitted };
}

export function pictureBorderPatch(
	picture: PptxImageLikeElement,
	border: { color: string; width: number; dash: NonNullable<ShapeStyle['strokeDash']> },
): Partial<PptxImageLikeElement> {
	const shapeStyle: ShapeStyle = { ...picture.shapeStyle };
	delete shapeStyle.strokeColorXml;
	delete shapeStyle.strokeColorRef;
	delete shapeStyle.strokeOpacity;
	delete shapeStyle.strokeGradientXml;
	delete shapeStyle.strokeGradientStops;
	delete shapeStyle.strokePatternXml;
	delete shapeStyle.customDashSegments;
	delete shapeStyle.customDashSegmentXml;
	delete shapeStyle.customDashXml;
	return {
		shapeStyle: {
			...shapeStyle,
			strokeColor: border.color,
			strokeWidth: border.width,
			strokeDash: border.dash,
			strokeFillMode: border.width > 0 ? 'solid' : 'none',
		},
	};
}

export function isDirectPicture(
	element: PptxElement | null | undefined,
): element is PptxImageLikeElement {
	return element?.type === 'picture' || element?.type === 'image';
}
