// Replacing a picture's recolour. Apart from the gallery's choices (`picture-recolor.ts`), so that
// Picture Format carries none of them.
import {
	patchPictureEffects,
	type DrawingPictureEffect,
	type PictureEffectPatch,
} from './picture-effects';

/** Sepia as PowerPoint writes it: a black to warm-tan duotone. */
export const SEPIA_DUOTONE = { color1: '#000000', color2: '#D9C3A5' } as const;

/** `a:lum` values of PowerPoint's Washout recolor. */
export const WASHOUT_LUM = { bright: 70, contrast: -70 } as const;

export const isWashout = (effect: DrawingPictureEffect): boolean =>
	effect.kind === 'luminance' &&
	effect.brightness === WASHOUT_LUM.bright / 100 &&
	effect.contrast === WASHOUT_LUM.contrast / 100;

/** `source` with `patch` in place of its recolour; the other effects stay. */
export const replaceRecolor = (
	source: readonly DrawingPictureEffect[],
	patch: PictureEffectPatch,
): DrawingPictureEffect[] =>
	patchPictureEffects(
		source.filter(
			(effect) =>
				effect.kind !== 'grayscale' &&
				!isWashout(effect) &&
				!(effect.kind === 'standard' && (effect.name === 'duotone' || effect.name === 'biLevel')),
		),
		patch,
	);
