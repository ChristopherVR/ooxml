/**
 * Slide-background patch builders for the Format Background controls.
 *
 * The stage paints a slide's background facets with a fixed precedence (image
 * over gradient over pattern over solid colour, see `slide-background.ts`).
 * PowerPoint's Format Background pane is exclusive: choosing a solid fill
 * REPLACES a picture or gradient fill, and choosing a picture replaces the
 * gradient. The panels used to patch a single facet, so picking a colour on a
 * slide that carried a picture background changed nothing visible (the
 * picture stayed on top) and the deck saved with both, which PowerPoint then
 * rendered the same way.
 *
 * Pure decision functions: each returns the `PptxSlide` patch a binding hands
 * to its slide-update operation.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

/** Fields a background choice replaces. */
export type SlideBackgroundPatch = Pick<
	PptxSlide,
	| 'backgroundColor'
	| 'backgroundImage'
	| 'backgroundImagePath'
	| 'backgroundGradient'
	| 'backgroundPattern'
>;

/**
 * Merge `patch` into `slide`. A patch that sets or removes the background picture also drops
 * the package part the previous one was loaded from (`backgroundImagePath`), unless it names
 * one itself: a shared room uses that path in place of the picture, so a stale one would bring
 * the original background back.
 */
export function mergeSlidePatch(slide: PptxSlide, patch: Partial<PptxSlide>): PptxSlide {
	const next = { ...slide, ...patch };
	if ('backgroundImage' in patch && !('backgroundImagePath' in patch)) {
		delete next.backgroundImagePath;
	}
	return next;
}

/**
 * Solid fill: the colour becomes the whole background, so the picture,
 * gradient and pattern layers that would paint over it are cleared.
 */
export function solidBackgroundPatch(hex: string): SlideBackgroundPatch {
	return {
		backgroundColor: hex,
		backgroundImage: undefined,
		backgroundImagePath: undefined,
		backgroundGradient: undefined,
		backgroundPattern: undefined,
	};
}

/**
 * Picture fill: the image replaces a gradient or pattern. The solid colour is
 * kept underneath as the fallback the stage shows while the picture loads and
 * the colour that returns when the picture is removed again.
 */
export function imageBackgroundPatch(
	dataUrl: string,
): Omit<SlideBackgroundPatch, 'backgroundColor'> {
	return {
		backgroundImage: dataUrl,
		backgroundImagePath: undefined,
		backgroundGradient: undefined,
		backgroundPattern: undefined,
	};
}

/** Remove every slide-level facet so the slide inherits its layout background again. */
export function clearBackgroundPatch(): SlideBackgroundPatch {
	return {
		backgroundColor: undefined,
		backgroundImage: undefined,
		backgroundImagePath: undefined,
		backgroundGradient: undefined,
		backgroundPattern: undefined,
	};
}
