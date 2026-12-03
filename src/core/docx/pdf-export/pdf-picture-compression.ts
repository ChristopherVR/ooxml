import { zlibSync } from 'fflate';
import { encodePrintJpeg, recompressPrintJpeg } from '../../drawingml/jpeg-wasm/encode';
import { RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { pdfPictureResource } from '../../pdf/write/pdf-picture-resource';
import type { PdfImageResource } from '../../pdf/write/pdf-vector';
import { resampleWordBitmap, wordBitmapPixels, wordBitmapTwipScale } from './pdf-bitmap-resample';

/** Standard Word PDF export re-encodes supported JPEGs at their original dimensions. */
export async function wordPrintJpeg(resource: PdfImageResource): Promise<PdfImageResource> {
	const { colorSpace, width, height, data } = resource;
	if (colorSpace === 'DeviceCMYK' || width * height > RASTER_IMAGE_LIMITS.maxPixels)
		return resource;
	const jpeg = await recompressPrintJpeg(data, width, height);
	return jpeg ? { ...resource, data: jpeg } : resource;
}

/** A color covering more than a third of the image is a candidate in the two-counter vote. */
function hasLargeFlatColor(rgb: Uint8Array): boolean {
	let first = 0;
	let second = 0;
	let firstVotes = 0;
	let secondVotes = 0;
	for (let i = 0; i < rgb.length; i += 3) {
		const color = (rgb[i]! << 16) | (rgb[i + 1]! << 8) | rgb[i + 2]!;
		if (color === first) firstVotes++;
		else if (color === second) secondVotes++;
		else if (firstVotes === 0) {
			first = color;
			firstVotes = 1;
		} else if (secondVotes === 0) {
			second = color;
			secondVotes = 1;
		} else {
			firstVotes--;
			secondVotes--;
		}
	}
	if (!firstVotes && !secondVotes) return false;
	const limit = rgb.length / 9;
	let firstCount = 0;
	let secondCount = 0;
	for (let i = 0; i < rgb.length; i += 3) {
		const color = (rgb[i]! << 16) | (rgb[i + 1]! << 8) | rgb[i + 2]!;
		if (color === first && ++firstCount > limit) return true;
		if (color === second && ++secondCount > limit) return true;
	}
	return false;
}

/** Encode opaque PNG photographs with the print JPEG profile when the encoded stream is smaller. */
export async function wordPrintPng(
	bytes: Uint8Array,
	resource: PdfImageResource,
): Promise<PdfImageResource> {
	const { alpha, data } = resource;
	if (alpha) {
		if (resource.filter || alpha.filter || alpha.matte || data.length !== alpha.data.length * 3)
			return resource;
		// For a PNG kept at its original resolution Word truncates RGB premultiplied by alpha.
		const premultiplied = data.map((sample, index) =>
			Math.floor((sample * alpha.data[Math.floor(index / 3)]!) / 255),
		);
		return { ...resource, data: premultiplied, alpha: { ...alpha, matte: [0, 0, 0] } };
	}
	const existingSize = resource.filter ? resource.data.length : zlibSync(resource.data).length;
	// The standard color JPEG's tables and headers already require more than this.
	if (existingSize < 600) return resource;
	const pixels = resource.filter ? pdfPictureResource(bytes, { allowLarge: true }) : resource;
	if (!pixels || pixels.filter || pixels.alpha || hasLargeFlatColor(pixels.data)) return resource;
	const jpeg = await encodePrintJpeg(pixels.width, pixels.height, pixels.data);
	return jpeg && jpeg.length < existingSize
		? { width: pixels.width, height: pixels.height, filter: 'DCTDecode', data: jpeg }
		: resource;
}

/** Reduce each axis above Word's standard PDF resolution limit, then choose its encoding. */
export async function downsampleWordPicture(
	bytes: Uint8Array,
	resource: PdfImageResource,
	drawnWidth: number,
	drawnHeight: number,
): Promise<PdfImageResource | undefined> {
	const scale = wordBitmapTwipScale(drawnWidth, drawnHeight) || 1;
	const width = wordBitmapPixels(resource.width, drawnWidth * scale);
	const height = wordBitmapPixels(resource.height, drawnHeight * scale);
	if (width === resource.width && height === resource.height) return undefined;
	const pixels = resource.filter ? pdfPictureResource(bytes, { allowLarge: true }) : resource;
	if (!pixels) return undefined;
	const resized = resampleWordBitmap(pixels, width, height);
	if (!resized) return undefined;
	const deflated = zlibSync(resized.data);
	const jpeg =
		deflated.length >= 600 && (resized.alpha || !hasLargeFlatColor(resized.data))
			? await encodePrintJpeg(width, height, resized.data)
			: undefined;
	return jpeg && jpeg.length < deflated.length
		? { ...resized, data: jpeg, filter: 'DCTDecode' }
		: { ...resized, data: deflated, filter: 'FlateDecode' };
}
