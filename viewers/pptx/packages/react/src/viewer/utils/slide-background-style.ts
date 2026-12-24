import type { SlideBackgroundSize, SlideBackgroundSource } from 'ooxml-ui/pptx';
import {
	authorColorsStyle,
	combinedBackgroundStretch,
	getSlideBackgroundStyle,
	stretchedBackgroundCombinedOutsets,
} from 'ooxml-ui/pptx';
import type { PicturePptxElement } from 'pptx-viewer-core';
import type { CSSProperties } from 'react';

import { getImageEffectsFilter } from './shape-visual-effects';

/**
 * Whether the stage paints the background picture itself, not `SlideBackgroundImageLayer`: a crop
 * together with a moved destination has to cover the cropped edges, which only the shared CSS
 * does. A picture with colour effects keeps its layer, which can filter it.
 */
export function stagePaintsBackgroundPicture(slide: SlideBackgroundSource | undefined): boolean {
	const properties = slide?.backgroundImageProperties;
	return (
		Boolean(slide?.backgroundImage) &&
		combinedBackgroundStretch(properties) !== undefined &&
		stretchedBackgroundCombinedOutsets(properties) === undefined &&
		!getImageEffectsFilter({ id: 'bg', type: 'picture', ...properties } as PicturePptxElement)
	);
}

/**
 * Adapt the framework-neutral kebab-case slide background map for React.
 *
 * `slideSize` (the deck's authored px size) is only needed to anchor a
 * `shadeToTitle` gradient on its title placeholder; omitting it keeps the
 * plain authored gradient (see `getSlideBackgroundStyle`).
 */
export function getReactSlideBackgroundStyle(
	slide: SlideBackgroundSource | undefined,
	slideSize?: SlideBackgroundSize,
): CSSProperties {
	const style = getSlideBackgroundStyle(slide, slideSize);
	const stagePaints = stagePaintsBackgroundPicture(slide);
	// The `--pptx-slide-bg-*` custom properties a background-filled shape paints with.
	const variables = Object.fromEntries(
		Object.entries(style).filter(([key]) => key.startsWith('--')),
	) as CSSProperties;
	return {
		...authorColorsStyle,
		...variables,
		backgroundColor: style['background-color'] as CSSProperties['backgroundColor'],
		backgroundImage:
			slide?.backgroundImage && !stagePaints
				? undefined
				: (style['background-image'] as CSSProperties['backgroundImage']),
		backgroundSize: style['background-size'] as CSSProperties['backgroundSize'],
		backgroundRepeat: style['background-repeat'] as CSSProperties['backgroundRepeat'],
		...(stagePaints && {
			backgroundPosition: style['background-position'] as CSSProperties['backgroundPosition'],
		}),
	};
}
