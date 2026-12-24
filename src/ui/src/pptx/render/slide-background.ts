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
import { colorWithOpacity, cssPaint } from 'ooxml-core/color';
import { cssDrawingUrl, cssPictureUrl } from 'ooxml-core/opc';
import type { PptxImageProperties, PptxSlide } from 'ooxml-core/pptx';

import { authorColorsStyle } from './author-colors';
import { resolveShadeToTitleBackgroundImage } from './background-shade-to-title';
import type { ShadeToTitleSource } from './background-shade-to-title';
import type { CssStyleMap } from './element-style-transform';
import { getPatternSvg } from './fill-style';
import { combinedBackgroundStretch, coverCroppedEdges } from './slide-background-combined';
import {
	needsSlideSize,
	stretchedBackgroundDestination,
	stretchedDestinationStyle,
} from './slide-background-destination';
import {
	slideBackgroundVariables,
	stretchedBackgroundCombinedOutsets,
	stretchedBackgroundCrop,
	stretchedBackgroundStyle,
} from './slide-background-fill';
import { slideBackgroundTile } from './slide-background-tile';

/** Default slide stage colour when a slide carries no usable background. */
export const DEFAULT_SLIDE_BACKGROUND = '#ffffff';

/**
 * The slide's logical pixel size, used to anchor title gradients, full-size
 * offset pictures and background-filled shapes. Without it, title gradients
 * remain unanchored and full-size offset pictures use the ordinary image fill.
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

function picturePaint(
	picture: string,
	properties: PptxImageProperties | undefined,
	baseColor: string,
): string {
	const effects = properties?.imageEffects;
	const amount = effects?.alphaModFix;
	if (
		!effects ||
		amount === undefined ||
		!Number.isFinite(amount) ||
		amount < 0 ||
		amount >= 100 ||
		effects.alphaInv ||
		effects.alphaCeiling ||
		effects.alphaFloor ||
		effects.alphaMod ||
		effects.alphaRepl !== undefined ||
		effects.alphaBiLevel !== undefined
	) {
		return picture;
	}
	if (amount === 0) return 'none';
	const veil = colorWithOpacity(baseColor, (100 - amount) / 100);
	if (veil === baseColor) return picture;
	// Over the same opaque color, this layer multiplies every source pixel's alpha.
	// It inherits the picture's geometry, unlike opacity on the whole slide stage.
	return `linear-gradient(${veil}, ${veil}), ${picture}`;
}

/**
 * Build the background portion of the slide stage style from a slide's
 * resolved background fields. Returns only `background-*` properties, the
 * `--pptx-slide-bg-*` custom properties a background-filled shape paints
 * with, and what keeps both in a forced colours mode ({@link authorColorsStyle}), so the caller can spread it into the rest of the stage style.
 */
export function getSlideBackgroundStyle(
	slide: SlideBackgroundSource | undefined,
	slideSize?: SlideBackgroundSize,
): CssStyleMap {
	const style: CssStyleMap = {
		// Kebab-case like the rest of this map: some surfaces write it with `setProperty`.
		'forced-color-adjust': authorColorsStyle.forcedColorAdjust,
	};
	const address = cssPictureUrl(slide?.backgroundImage);
	const gradient = cssPaint(slide?.backgroundGradient);
	const crop = address
		? stretchedBackgroundCrop(slide?.backgroundImageProperties, slideSize)
		: undefined;

	// Base solid colour. For pattern fills the parser leaves `backgroundColor`
	// set to the foreground colour, so prefer the pattern's `bgColor` as the
	// flat fallback beneath the SVG tile.
	const pattern = slide?.backgroundPattern;
	const solid =
		slide?.backgroundColor && slide.backgroundColor !== 'transparent'
			? slide.backgroundColor
			: undefined;
	const baseColor = cssPaint(pattern?.bgColor ?? solid) ?? DEFAULT_SLIDE_BACKGROUND;
	style['background-color'] = baseColor;

	// Image fill takes precedence over a gradient; the gradient string from the
	// parser is already a complete `linear-gradient(...)` / `radial-gradient(...)`.
	const placed =
		!crop && address
			? (stretchedBackgroundCombinedOutsets(slide?.backgroundImageProperties) ??
				stretchedBackgroundDestination(slide?.backgroundImageProperties, slideSize))
			: undefined;
	const combined =
		!crop && !placed && address
			? combinedBackgroundStretch(slide?.backgroundImageProperties)
			: undefined;
	const usable = combined && !needsSlideSize(combined, slideSize) ? combined : undefined;
	const destination = placed ?? usable;
	const tile = slide?.backgroundImage
		? slideBackgroundTile(slide.backgroundImageProperties, slide.backgroundImage, slideSize)
		: undefined;
	if (address) {
		const picture = picturePaint(
			tile?.picture ?? address,
			slide?.backgroundImageProperties,
			baseColor,
		);
		style['background-image'] =
			usable && picture !== 'none' ? coverCroppedEdges(usable, picture, baseColor) : picture;
		style['background-size'] = '100% 100%';
		style['background-repeat'] = 'no-repeat';
		if (tile) Object.assign(style, tile.style);
		else if (crop) Object.assign(style, stretchedBackgroundStyle(crop, slideSize));
		else if (destination) Object.assign(style, stretchedDestinationStyle(destination, slideSize));
	} else if (slide && gradient) {
		// `slide.backgroundShadeToTitle` (legacy PowerPoint 97-2003
		// `<p:bgPr shadeToTitle="1">`) anchors the gradient on the slide's title
		// placeholder as a rectangular path gradient, COM-measured pixel-accurate
		// against real PowerPoint; see `background-shade-to-title.ts`. Falls back
		// to the plain authored gradient when the slide has no title placeholder
		// shape of its own, or when the caller has not supplied `slideSize`.
		const anchored = slide.backgroundShadeToTitle
			? resolveShadeToTitleBackgroundImage(slide, slideSize?.widthPx, slideSize?.heightPx)
			: undefined;
		style['background-image'] = anchored ?? gradient;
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
			style['background-image'] = cssDrawingUrl(svg);
			style['background-repeat'] = 'repeat';
		}
	}

	// The same paint as custom properties, for a shape inside the stage that
	// fills with the slide background (`slide-background-fill.ts`).
	return { ...style, ...slideBackgroundVariables(style, slideSize, crop, destination, tile) };
}
