import { MAX_PICTURE_EDIT_BYTES } from '../../drawingml/picture-raster-header';
import { normalizeWordClipboardHtml } from './word-html';

/** Match the visible fallback images, ignoring VML duplicates and list markers.
 * A lone clipboard bitmap can substitute for one local Word clip file. For
 * multiple images the bitmap may be a composite, so only use inline bytes. */
export function wordClipboardPictures(html: string): readonly string[] {
	const sources: string[] = [];
	if (!/<img\b/i.test(html) || html.length > MAX_PICTURE_EDIT_BYTES * 2) return sources;
	normalizeWordClipboardHtml(html, {
		picture(source) {
			sources.push(source);
			return undefined;
		},
	});
	return sources;
}

export const clipboardPictureLimit = MAX_PICTURE_EDIT_BYTES;

export { readSuppliedPicture as wordClipboardPicture } from '../raster-picture';
