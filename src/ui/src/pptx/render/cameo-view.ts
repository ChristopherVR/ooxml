/**
 * What a picture with a live camera (a Cameo) shows over its poster: the camera on the slide that is
 * edited or shown, and the last picture of it on every still of the slide.
 *
 * @module render/cameo-view
 */
import type { PptxElement } from 'ooxml-core/pptx';

export interface CameoView {
	readonly tag: 'pptx-ui-cameo-preview' | 'pptx-ui-cameo-still';
	readonly attributes: Readonly<Record<string, string>>;
}

/** `undefined` for every other element. `live` is the editing canvas or the running show. */
export function cameoView(
	element: PptxElement,
	live: boolean,
	translate: ((key: string) => string) | undefined,
): CameoView | undefined {
	if ((element.type !== 'image' && element.type !== 'picture') || !element.liveFeed)
		return undefined;
	const id = { 'cameo-id': element.id };
	if (!live) return { tag: 'pptx-ui-cameo-still', attributes: id };
	return {
		tag: 'pptx-ui-cameo-preview',
		attributes: {
			...id,
			...(translate && {
				'camera-label': translate('pptx.insert.cameo'),
				'choice-label': translate('pptx.cameo.camera'),
				'default-label': translate('pptx.cameo.defaultCamera'),
				'unavailable-label': translate('pptx.cameo.unavailable'),
				'missing-label': translate('pptx.cameo.cameraMissing'),
			}),
		},
	};
}
