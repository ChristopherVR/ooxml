/**
 * Slide-background style resolution.
 *
 * Maps a `PptxSlide`'s already-resolved background fields to a neutral CSS map
 * for the slide stage. The core parser resolves the theme/master chain onto the
 * slide, so here we only translate the resolved fields to CSS. Pure TypeScript
 * shared by the React, Vue, and Angular bindings (each casts the map to its
 * framework's CSS type).
 *
 * Precedence (highest first): image fill -> gradient -> pattern -> solid colour.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { resolveShadeToTitleBackgroundImage } from './background-shade-to-title';
import type { ShadeToTitleSource } from './background-shade-to-title';
import type { CssStyleMap } from './element-style-transform';
import { getPatternSvg } from './fill-style';
import {
	stretchedBackgroundDestination,
	stretchedDestinationStyle,
} from './slide-background-destination';
import {
	slideBackgroundVariables,
	stretchedBackgroundCrop,
	stretchedBackgroundStyle,
} from './slide-background-fill';

/** Default slide stage colour when a slide carries no usable background. */
export const DEFAULT_SLIDE_BACKGROUND = '#ffffff';

/**
 * The slide's own pixel size, needed only to anchor a `shadeToTitle`
 * gradient on the title placeholder's bounds (see
 * `background-shade-to-title.ts`). Optional: a caller that omits it still
 * gets the plain authored gradient, matching this project's prior behaviour.
 */
export interface SlideBackgroundSize {
	widthPx: number;
	heightPx: number;
}

/**
 * The resolved background fields a stage paints from. A `PptxSlide` satisfies
 * it, and so does a layout preview, whose thumbnail paints the same way.
 */
export type SlideBackgroundSource = Pick<
	PptxSlide,
	'backgroundColor' | 'backgroundImage' | 'backgroundImageProperties' | 'backgroundPattern'
> &
	ShadeToTitleSource;

/**
 * Build the background portion of the slide stage style from a slide's
 * resolved background fields. Returns only `background-*` properties, and the
 * `--pptx-slide-bg-*` custom properties a background-filled shape paints
 * with, so the caller can spread it into the rest of the stage style.
 */
export function getSlideBackgroundStyle(
	slide: SlideBackgroundSource | undefined,
	slideSize?: SlideBackgroundSize,
): CssStyleMap {
	const style: CssStyleMap = {};
	const crop = slide?.backgroundImage
		? stretchedBackgroundCrop(slide.backgroundImageProperties)
		: undefined;

	// Base solid colour. For pattern fills the parser leaves `backgroundColor`
	// set to the foreground colour, so prefer the pattern's `bgColor` as the
	// flat fallback beneath the SVG tile.
	const pattern = slide?.backgroundPattern;
	const solid =
		slide?.backgroundColor && slide.backgroundColor !== 'transparent'
			? slide.backgroundColor
			: undefined;
	style['background-color'] = pattern?.bgColor ?? solid ?? DEFAULT_SLIDE_BACKGROUND;

	// Image fill takes precedence over a gradient; the gradient string from the
	// parser is already a complete `linear-gradient(...)` / `radial-gradient(...)`.
	const destination =
		!crop && slide?.backgroundImage
			? stretchedBackgroundDestination(slide.backgroundImageProperties)
			: undefined;
	if (slide?.backgroundImage) {
		style['background-image'] = `url(${slide.backgroundImage})`;
		style['background-size'] = '100% 100%';
		style['background-repeat'] = 'no-repeat';
		if (crop) Object.assign(style, stretchedBackgroundStyle(crop));
		else if (destination) Object.assign(style, stretchedDestinationStyle(destination));
	} else if (slide?.backgroundGradient) {
		// `slide.backgroundShadeToTitle` (legacy PowerPoint 97-2003
		// `<p:bgPr shadeToTitle="1">`) anchors the gradient on the slide's title
		// placeholder as a rectangular path gradient, COM-measured pixel-accurate
		// against real PowerPoint; see `background-shade-to-title.ts`. Falls back
		// to the plain authored gradient when the slide has no title placeholder
		// shape of its own, or when the caller has not supplied `slideSize`.
		const anchored = slide.backgroundShadeToTitle
			? resolveShadeToTitleBackgroundImage(slide, slideSize?.widthPx, slideSize?.heightPx)
			: undefined;
		style['background-image'] = anchored ?? slide.backgroundGradient;
		if (anchored) {
			style['background-size'] = '100% 100%';
			style['background-repeat'] = 'no-repeat';
		}
	} else if (pattern) {
		const svg = getPatternSvg(
			pattern.preset,
			pattern.fgColor ?? solid ?? '#000000',
			pattern.bgColor ?? DEFAULT_SLIDE_BACKGROUND,
		);
		if (svg) {
			style['background-image'] = `url("data:image/svg+xml,${encodeURIComponent(svg)}")`;
			style['background-repeat'] = 'repeat';
		}
	}

	// The same paint as custom properties, for a shape inside the stage that
	// fills with the slide background (`slide-background-fill.ts`).
	return { ...style, ...slideBackgroundVariables(style, slideSize, crop, destination) };
}
