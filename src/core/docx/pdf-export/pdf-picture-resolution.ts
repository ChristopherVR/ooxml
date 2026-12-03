import { reduceRasterArea } from '../../drawingml/raster-area-resample';
import { pdfPictureResource } from '../../pdf/write/pdf-picture-resource';
import type { PdfImageResource } from '../../pdf/write/pdf-vector';
import { PIXELS_PER_INCH } from '../../units';

/** Word's standard export expands dense, opaque indexed PNGs to a 200 ppi RGB image. */
export function reduceIndexedPdfPicture(
	bytes: Uint8Array,
	resource: PdfImageResource,
	drawnWidth: number,
	drawnHeight: number,
): PdfImageResource | undefined {
	// Indexed pictures keep their palette at densities where Word already reduces RGB pictures.
	const testedIndexedPpi = 450;
	const targetPpi = 200;
	if (
		!(drawnWidth > 0 && drawnHeight > 0) ||
		(resource.width * PIXELS_PER_INCH) / drawnWidth < testedIndexedPpi ||
		(resource.height * PIXELS_PER_INCH) / drawnHeight < testedIndexedPpi
	)
		return undefined;
	const decoded = pdfPictureResource(bytes);
	if (!decoded || decoded.filter || decoded.alpha) return undefined;
	const width = Math.max(1, Math.floor((drawnWidth * targetPpi) / PIXELS_PER_INCH));
	const height = Math.max(1, Math.floor((drawnHeight * targetPpi) / PIXELS_PER_INCH));
	return resizePdfRgb(decoded, width, height);
}

/** Reduce an opaque RGB image after the picture's sample effects have been applied. */
export function resizePdfRgb(
	resource: PdfImageResource,
	width: number,
	height: number,
): PdfImageResource {
	return {
		width,
		height,
		data: reduceRasterArea(resource.data, resource.width, resource.height, width, height),
	};
}
