/**
 * A picture put in place of another one (Change Picture and the inspector's Replace Image), in
 * every binding.
 */
import {
	changedPictureFrame,
	naturalSizeAtDensity,
	pictureUrlDensity,
	readVectorOrTiffHeader,
	replacePicturePatch,
} from 'ooxml-core/pptx';
import type { PptxImageLikeElement } from 'ooxml-core/pptx';

import { probeNativeImageSize } from '../../image-native-size';

/**
 * The size at 96 pixels to the inch of a chosen picture file, as PowerPoint takes it, or
 * `undefined` when it cannot be told.
 */
export async function pictureFileSize(
	file: Blob,
	dataUrl: string,
): Promise<{ width: number; height: number } | undefined> {
	const own = readVectorOrTiffHeader(await file.arrayBuffer());
	if (own) return own.width && own.height ? { width: own.width, height: own.height } : undefined;
	const pixels = await probeNativeImageSize(dataUrl);
	return pixels && naturalSizeAtDensity(pixels, pictureUrlDensity(dataUrl));
}

/** Replace a picture by the one at `dataUrl`, keeping its place as PowerPoint does. */
export async function replacementPicturePatch(
	picture: PptxImageLikeElement,
	dataUrl: string,
): Promise<Partial<PptxImageLikeElement>> {
	const pixels = await probeNativeImageSize(dataUrl);
	const size = pixels && naturalSizeAtDensity(pixels, pictureUrlDensity(dataUrl));
	return { ...replacePicturePatch(dataUrl), ...(size && changedPictureFrame(picture, size)) };
}
