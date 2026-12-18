import { optimizePdfPicture } from 'ooxml-core/pdf/write';
import type { PdfImageResource } from 'ooxml-core/pdf/write';

import type { DisplayItem } from './pdf-vector-display-list';

/** Pictures already optimized in this export, with the largest size each one is good for. */
export type OptimizedImages = Map<
	PdfImageResource,
	{ width: number; height: number; resource: PdfImageResource }
>;

/**
 * Save as PDF > Optimize for > Minimum size: downsample and recompress the pictures of a slide to
 * 150 ppi at the size they are drawn (the core writer's `optimizePdfPicture`, also used by the
 * headless export). The drawn size includes the scale of the item's matrix (a resized group). A
 * picture that is used at several places is encoded again only when a later one is drawn larger;
 * never upscaled. `cache` is per export so repeated pictures are not re-encoded.
 */
export async function optimizeSlideImages(
	items: readonly DisplayItem[],
	cache: OptimizedImages,
	/** The page's document: its canvas encodes the JPEGs (the Node-only encoder cannot run in a browser). */
	doc?: Document,
): Promise<number> {
	const encodeJpeg = doc ? canvasJpegEncoder(doc) : undefined;
	let downsampled = 0;
	for (const item of items) {
		if (item.kind !== 'image') continue;
		const source = item.image;
		const [a, b, c, d] = item.matrix;
		let width = item.width * Math.hypot(a, b);
		let height = item.height * Math.hypot(c, d);
		const hit = cache.get(source);
		if (hit && hit.width >= width && hit.height >= height) {
			item.image = hit.resource;
			continue;
		}
		width = Math.max(width, hit?.width ?? 0);
		height = Math.max(height, hit?.height ?? 0);
		const result = await optimizePdfPicture(source, width, height, {
			optimizeFor: 'minimumSize',
			...(encodeJpeg && { encodeJpeg }),
		});
		cache.set(source, { width, height, resource: result.resource });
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
