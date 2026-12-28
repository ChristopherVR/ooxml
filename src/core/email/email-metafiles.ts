// BMP, TIFF, EMF and WMF pictures are prepared before the body is laid out: the
// layout reads its pictures at once, and the replay does not. The bytes come from anyone who can
// send mail, so one replay is bounded by `convertMetafilePicture` and all of them together here.

import { convertMetafilePicture, isMetafilePicture } from '../drawingml/metafile-picture';
import { pdfRgbaPicture } from '../pdf/write/index';
import type { EmailBlock } from './html-blocks';
import { isBmpOrTiff, legacyResource, type PictureResolver } from './pictures';
import { shownPictures } from './shown-pictures';

export const EMAIL_METAFILE_LIMITS = {
	pictures: 64,
	pixels: 24_000_000,
	/** No replay starts later than this after the first one. */
	milliseconds: 10_000,
	/** The longest side of a picture whose size the message does not give. */
	side: 2048,
};

export async function prepareEmailPictures(
	blocks: readonly EmailBlock[],
	pictures: PictureResolver,
	fonts: readonly Uint8Array[],
	limits = EMAIL_METAFILE_LIMITS,
): Promise<void> {
	const found = new Map<string, { bytes: Uint8Array; width: number; height: number }>();
	const others = new Set<string>();
	for (const { src, width, height } of shownPictures(blocks)) {
		if (others.has(src)) continue;
		let picture = found.get(src);
		if (!picture) {
			const bytes = found.size < limits.pictures ? pictures.deferredBytes(src) : undefined;
			if (!bytes || !(isBmpOrTiff(bytes) || isMetafilePicture(bytes))) {
				others.add(src);
				continue;
			}
			found.set(src, (picture = { bytes, width: 0, height: 0 }));
		}
		// Twice the size it is drawn at, for paper, and its own size when only one side is known.
		const sized = width && height;
		picture.width = Math.max(picture.width, sized ? width * 2 : limits.side);
		picture.height = Math.max(picture.height, sized ? height * 2 : limits.side);
	}
	const start = Date.now();
	let { pixels } = limits;
	let index = 0;
	for (const [src, { bytes, width, height }] of found) {
		if (pixels <= 0 || Date.now() - start > limits.milliseconds) return;
		if (isBmpOrTiff(bytes)) {
			const image = await legacyResource(bytes);
			if (!image || image.width * image.height > pixels) continue;
			pixels -= image.width * image.height;
			pictures.seed(src, image);
			continue;
		}
		const replay = await convertMetafilePicture(bytes, {
			width,
			height,
			fonts,
			idPrefix: `mail-mf-${index++}`,
		});
		if (!replay || !('raster' in replay)) continue;
		const { raster } = replay;
		if (raster.width * raster.height > pixels) continue;
		// A damaged metafile can replay as nothing: its description says more than an empty space.
		if (isEmpty(raster.rgba)) continue;
		const resource = pdfRgbaPicture(raster);
		if (!resource) continue;
		pixels -= resource.width * resource.height;
		pictures.seed(src, resource);
	}
}

function isEmpty(rgba: Uint8Array | Uint8ClampedArray): boolean {
	for (let alpha = 3; alpha < rgba.length; alpha += 4) if (rgba[alpha]) return false;
	return true;
}
