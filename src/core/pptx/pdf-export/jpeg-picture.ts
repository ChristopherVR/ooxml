import { decodeInspectedJpeg } from '../../drawingml/jpeg-raster';
import type { PdfImageResource } from '../../pdf/write';

/** Decode a JPEG already validated and bounded by pdfPictureResource. */
export async function decodePdfJpeg(
	image: PdfImageResource,
): Promise<PdfImageResource | undefined> {
	try {
		const { rgb, width, height } = await decodeInspectedJpeg(image.data, {
			pixelWidth: image.width,
			pixelHeight: image.height,
		});
		return { width, height, data: rgb };
	} catch {
		// Keep the original JPEG and report that the effect could not be applied.
	}
	return undefined;
}
