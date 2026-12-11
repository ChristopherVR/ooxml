import type { PptxSlide } from '../../types';
import { mapCustomShowActions, normalizeCustomShowIds } from '../../utils/custom-show-actions';
import type { PptxHandlerSaveOptions } from '../types';

/**
 * `p:custShow/@id` is an `xsd:unsignedInt`. When the caller's custom shows carry any other id
 * (a UUID from an editor, say), give those shows the next free number and carry the change to
 * everything that names a show: `p:showPr/p:custShow/@id` and `ppaction://customshow?id=`
 * actions and hyperlinks on the slides. Nothing changes when every id is already valid and unique.
 */
export function withValidCustomShowIds(
	slides: PptxSlide[],
	options: PptxHandlerSaveOptions | undefined,
): { slides: PptxSlide[]; options: PptxHandlerSaveOptions | undefined } {
	if (!options?.customShows) {
		return { slides, options };
	}
	const { customShows } = options;
	const { shows, idMap } = normalizeCustomShowIds(customShows);
	if (idMap.size === 0) {
		// Repeated IDs may need renumbering without redirecting links to the first occurrence.
		return {
			slides,
			options: shows.every((show, i) => show === customShows[i])
				? options
				: { ...options, customShows: shows },
		};
	}
	const properties = options.presentationProperties;
	const showId = properties?.showSlidesCustomShowId;
	return {
		slides: mapCustomShowActions(slides, (id) => idMap.get(id) ?? id).slides,
		options: {
			...options,
			customShows: shows,
			...(properties && showId !== undefined && idMap.has(showId)
				? { presentationProperties: { ...properties, showSlidesCustomShowId: idMap.get(showId) } }
				: {}),
		},
	};
}
