import { optimizePdfPicture } from 'ooxml-core/pdf/write';
import type { PdfImageResource } from 'ooxml-core/pdf/write';

import type { DisplayItem } from './pdf-vector-display-list';

/**
 * Save as PDF > Optimize for > Minimum size: downsample and recompress the pictures of a slide to
 * 150 ppi at the size they are drawn (the core writer's `optimizePdfPicture`, also used by the
 * headless export). A picture that is used at several places is optimized once per size it needs
 * the most of; never upscaled. `cache` is per export so repeated pictures are not re-encoded.
 */
export async function optimizeSlideImages(
	items: readonly DisplayItem[],
	cache: Map<PdfImageResource, { drawn: number; resource: PdfImageResource }>,
	/** The page's document: its canvas encodes the JPEGs (the Node-only encoder cannot run in a browser). */
	doc?: Document,
): Promise<number> {
	const encodeJpeg = doc ? canvasJpegEncoder(doc) : undefined;
	let downsampled = 0;
	for (const item of items) {
		if (item.kind !== 'image') continue;
		const source = item.image;
		const drawn = Math.max(item.width, item.height);
		const hit = cache.get(source);
		if (hit && hit.drawn >= drawn) {
			item.image = hit.resource;
			continue;
		}
		const result = await optimizePdfPicture(source, item.width, item.height, {
			optimizeFor: 'minimumSize',
			...(encodeJpeg && { encodeJpeg }),
		});
		cache.set(source, { drawn, resource: result.resource });
		item.image = result.resource;
		if (result.downsampled) downsampled++;
	}
	return downsampled;
}

/** A JPEG encoder on the document's canvas, for `optimizePdfPicture` in a browser. */
function canvasJpegEncoder(doc: Document) {
	return async (width: number, height: number, rgb: Uint8Array, quality: number) => {
		const canvas = doc.createElement('canvas');
		canvas.width = width;
		canvas.height = height;
		const context = canvas.getContext('2d');
		if (!context) throw new Error('No canvas');
		const rgba = new Uint8ClampedArray(width * height * 4);
		for (let i = 0, j = 0; i < rgb.length; i += 3, j += 4) {
			rgba[j] = rgb[i]!;
			rgba[j + 1] = rgb[i + 1]!;
			rgba[j + 2] = rgb[i + 2]!;
			rgba[j + 3] = 255;
		}
		context.putImageData(new ImageData(rgba, width, height), 0, 0);
		const blob = await new Promise<Blob | null>((resolve) =>
			canvas.toBlob(resolve, 'image/jpeg', quality),
		);
		if (!blob) throw new Error('No JPEG');
		return new Uint8Array(await blob.arrayBuffer());
	};
}
