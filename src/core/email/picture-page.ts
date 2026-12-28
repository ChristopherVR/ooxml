// An attached picture as a page of its own: at its size at 96 pixels to the inch, shrunk to fit
// within the margins, and turned upright as its Exif orientation says.

import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';
import { rasterMetadata } from '../drawingml/raster-metadata';
import type { EmailPdfOptions } from './pdf-export';
import { pageSize, type PdfWriter } from './pdf-flow';
import { isBmpOrTiff, legacyResource } from './pictures';

/** Where a unit square goes for each Exif orientation, as a matrix on the upright unit square. */
const TURNS: Readonly<Record<number, readonly [number, number, number, number, number, number]>> = {
	2: [-1, 0, 0, 1, 1, 0],
	3: [-1, 0, 0, -1, 1, 1],
	4: [1, 0, 0, -1, 0, 1],
	5: [0, -1, -1, 0, 1, 1],
	6: [0, -1, 1, 0, 0, 1],
	7: [0, 1, 1, 0, 0, 0],
	8: [0, 1, -1, 0, 1, 0],
};

function orientationOf(bytes: Uint8Array): number {
	try {
		const { mimeType } = inspectRasterImageStructure(
			bytes,
			{ ...RASTER_IMAGE_LIMITS, maxPixels: 48_000_000 },
			{ allowPngMetadataErrors: true },
		);
		return mimeType === 'image/jpeg' || mimeType === 'image/png'
			? (rasterMetadata(bytes, mimeType).orientation ?? 1)
			: 1;
	} catch {
		return 1;
	}
}

/** The page as a PDF, or `undefined` for unsupported pictures. */
export async function picturePage(
	writer: PdfWriter,
	bytes: Uint8Array,
	options: EmailPdfOptions,
): Promise<Uint8Array | undefined> {
	// A JPEG is copied as it is, so a photo may be larger than one that is decoded.
	const resource =
		isBmpOrTiff(bytes) || bytes[0] === 0x47
			? await legacyResource(bytes)
			: (bytes[0] === 0x89 || bytes[0] === 0xff) &&
				writer.pdfPictureResource(bytes, { allowLarge: bytes[0] === 0xff });
	if (!resource) return undefined;
	const { width, height, margin } = pageSize(options);
	const turn = TURNS[orientationOf(bytes)];
	const swapped = turn?.[0] === 0;
	const across = (swapped ? resource.height : resource.width) * 0.75;
	const down = (swapped ? resource.width : resource.height) * 0.75;
	const scale = Math.min(1, (width - 2 * margin) / across, (height - 2 * margin) / down);
	const page = new writer.PdfVectorPage(width, height);
	page.concat([across * scale, 0, 0, down * scale, margin, height - margin - down * scale]);
	if (turn) page.concat([...turn]);
	page.drawImage(resource);
	return writer.buildVectorPdf([page], {
		...(options.pdfA && { pdfA: true, pdfALevel: 'U' }),
		...(options.date && { date: options.date }),
	});
}
