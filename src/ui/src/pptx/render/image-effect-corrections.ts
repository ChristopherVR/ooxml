/**
 * image-effect-corrections.ts: CSS/SVG filter mapping for PowerPoint 2010+'s
 * Corrections and Color panels (`a14:sharpenSoften`, `a14:brightnessContrast`,
 * `a14:colorTemperature`, `a14:saturation`), parsed onto
 * {@link PptxImageEffects} as `sharpenSoften`, `brightnessContrast`,
 * `colorTemperature` and `colorSaturation`.
 *
 * These are distinct from the legacy `a:blip/@bright`/`@contrast` pair
 * (`PptxImageEffects.brightness`/`.contrast`, still handled directly in
 * `image-effects.ts`): PowerPoint 2007 wrote the legacy pair as the effect
 * itself, while the a14 corrections are the PowerPoint 2010+ Corrections/Color
 * gallery, recorded at 1/1000ths-of-a-percent precision. Both can be present
 * on the same picture and both apply (OOXML does not treat one as replacing
 * the other), so this module is purely additive to the legacy handling.
 *
 * Like the Artistic Effects gallery (see `isArtisticEffectRendered` in
 * `image-effects.ts`), PowerPoint's Corrections/Color panel bakes the chosen
 * correction into the stored bitmap and keeps the pristine original behind
 * `a14:imgLayer/@r:embed`. Measured on `e2e/fixtures/issue-132-gradient-fill.pptx`
 * (slide 1 logo, `brightnessContrast bright="-20000" contrast="-40000"`): the
 * main-blip PNG is a monotone tonal transform of the `.wdp` original (slope 0.7,
 * fitted per channel over every opaque pixel), so re-applying the panel values
 * on top of it darkens the picture twice. Core records the file's values in
 * `PptxImageEffects.prerenderedCorrections`; {@link renderedImageCorrections}
 * keeps only the fields that differ from that snapshot (i.e. ones changed in
 * this library's inspector), and everything below reads through it.
 *
 * Framework-agnostic: no React, Vue, Angular, Svelte or DOM imports.
 */
import type { PptxImageEffects, PptxImagePrerenderedCorrections } from 'ooxml-core/pptx';

import { correctionFilterTokens, sharpenFilterMarkup } from '../../picture-correction-filters';
import { svgIdToken } from './svg-id';

type CorrectionKey = keyof PptxImagePrerenderedCorrections;

/** Structural equality for the small flat records the four corrections use. */
function sameCorrection(
	live: Record<string, number | undefined> | undefined,
	baked: Record<string, number | undefined> | undefined,
): boolean {
	if (!live || !baked) {
		return live === baked;
	}
	const keys = new Set([...Object.keys(live), ...Object.keys(baked)]);
	for (const key of keys) {
		if (live[key] !== baked[key]) {
			return false;
		}
	}
	return true;
}

/**
 * The a14 corrections a renderer must actually apply: each of the four fields
 * whose live value differs from the baked-in snapshot. A field equal to its
 * snapshot is already in the bitmap; one with no snapshot was set in this
 * library and is applied as-is.
 */
export function renderedImageCorrections(
	effects: PptxImageEffects,
): PptxImagePrerenderedCorrections {
	const baked = effects.prerenderedCorrections;
	const isLive = (key: CorrectionKey): boolean =>
		Boolean(effects[key]) && !(baked && sameCorrection(effects[key], baked[key]));
	return {
		...(isLive('sharpenSoften') ? { sharpenSoften: effects.sharpenSoften } : {}),
		...(isLive('brightnessContrast') ? { brightnessContrast: effects.brightnessContrast } : {}),
		...(isLive('colorTemperature') ? { colorTemperature: effects.colorTemperature } : {}),
		...(isLive('colorSaturation') ? { colorSaturation: effects.colorSaturation } : {}),
	};
}

/**
 * The CSS `filter:` function tokens for an element's a14 corrections
 * (brightness/contrast, saturation, colour temperature, and softening).
 * Sharpening (a positive `sharpenSoften.amount`) is NOT included here: it
 * needs an SVG `feConvolveMatrix`, produced by {@link getImageSharpenFilter}
 * and appended by the caller as a `url(#id)` reference instead.
 *
 * Values already baked into the bitmap are skipped (see
 * {@link renderedImageCorrections}).
 */
export function getImageCorrectionsFilterTokens(imageEffects: PptxImageEffects): string[] {
	return correctionFilterTokens(renderedImageCorrections(imageEffects));
}

/** Stable SVG filter ID for an element's sharpen correction. */
export function getImageSharpenFilterId(elementId: string): string {
	return `sharpen-${svgIdToken(elementId)}`;
}

/**
 * The SVG `feConvolveMatrix` sharpen filter for a positive `sharpenSoften`
 * amount, or `undefined` when the element has none (or is only softened,
 * which {@link getImageCorrectionsFilterTokens} handles as a CSS `blur()`), or
 * when the sharpening is already baked into the bitmap.
 */
export function getImageSharpenFilter(
	effects: PptxImageEffects,
	elementId: string,
): { id: string; cssReference: string; filterMarkup: string } | undefined {
	const amount = renderedImageCorrections(effects).sharpenSoften?.amount;
	if (typeof amount !== 'number' || amount <= 0) {
		return undefined;
	}
	const id = getImageSharpenFilterId(elementId);
	return { id, cssReference: `url(#${id})`, filterMarkup: sharpenFilterMarkup(amount) };
}
