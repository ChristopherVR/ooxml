/**
 * `MediaPptxElement` -> `WAnyShape` conversion, split out of
 * `element-to-write-model.ts` to stay under this repo's 300-LOC file budget
 * (mirrors `ole-element-convert.ts`'s split).
 *
 * @module ppt/writer/media-element-convert
 */

import type { PptxElement } from '../../types';
import { degradeElement } from './degrade-element';
import { elementPlacement } from './element-rect';
import type { ConvertContext } from './element-to-write-model';
import { hyperlinkField } from './hyperlink-model';
import { dataUrlToWav } from './raster-utils';
import type { WAnyShape } from './write-model';

/**
 * Convert an audio media element with WAV data into a `WMedia` shape (see
 * `media-writer.ts` for why this embeds real playable bytes even though
 * PowerPoint's own 97-2003 exporter does not). The save pre-pass can also supply decoded
 * audio as WAV. Video and undecodable clips retain their preview and report a warning.
 */
export function convertMedia(element: PptxElement, ctx: ConvertContext): WAnyShape {
	const el = element as PptxElement & {
		mediaType?: string | undefined;
		mediaData?: string | undefined;
		mediaPath?: string | undefined;
	};
	if (el.mediaType === 'audio') {
		const wavBytes =
			(el.mediaPath ? ctx.resolvedMedia?.get(el.mediaPath) : undefined) ??
			(el.mediaData ? ctx.resolvedMedia?.get(el.mediaData) : undefined) ??
			dataUrlToWav(el.mediaData);
		if (wavBytes) {
			return {
				kind: 'media',
				wavBytes,
				soundName: element.name ?? 'Sound',
				...elementPlacement(element),
				...hyperlinkField(element.actionClick, ctx.hyperlinkCtx),
			};
		}
	}
	return degradeElement(element, ctx, `[${el.mediaType === 'audio' ? 'Audio' : 'Video'}]`);
}
