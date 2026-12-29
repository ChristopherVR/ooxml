import { pictureLuminanceTransfer } from '../../drawingml/picture-effects';
import type { VisioImage } from '../model';

/**
 * What a colour channel from 0 to 1 becomes: `clamp(slope * value + intercept) ** exponent`, with
 * the clamped value rounded to one of 255 levels before the exponent, as an SVG filter does.
 */
export interface VisioPictureTone {
	slope: number;
	intercept: number;
	exponent: number;
}

/** Visio drops the fraction of a level, which matters for the gamma of a dark colour. */
const HALF_LEVEL = 0.499 / 255;
/** Limit the slope as contrast approaches its maximum. */
const STEEPEST = 1e4;

/**
 * The Brightness, Contrast and Gamma cells of a picture as Visio 16 applies them, or `undefined`
 * when they are neutral. Contrast turns the colours about mid grey, half of the brightness is added
 * before it and half after, and gamma comes last. Measured: `picture-adjust-native.md`.
 */
export function visioPictureTone(
	image: Pick<VisioImage, 'brightness' | 'contrast' | 'gamma'>,
): VisioPictureTone | undefined {
	const { brightness = 0.5, contrast = 0.5, gamma = 1 } = image;
	if (brightness === 0.5 && contrast === 0.5 && gamma === 1) return undefined;
	// At full contrast Visio divides the 256 possible input levels into black and white.
	// A slope of 255 takes adjacent input levels straight from 0 to 1, independent of gamma.
	if (contrast === 1)
		return { slope: 255, intercept: 1 - Math.ceil(256 * (1 - brightness)), exponent: 1 };
	const slope = contrast <= 0.5 ? 2 * contrast : Math.min(STEEPEST, 0.5 / (1 - contrast));
	const exponent = 1 / gamma;
	if (brightness === 0.5 && contrast === 0.5) return { slope: 1, intercept: 0, exponent };
	const linear = pictureLuminanceTransfer(2 * brightness - 1, slope - 1);
	return { slope, intercept: linear.intercept - HALF_LEVEL, exponent };
}
