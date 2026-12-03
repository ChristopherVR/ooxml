import { PIXELS_PER_INCH, TWIPS_PER_INCH } from '../units/constants';

/** A DrawingML extent truncated to the whole twips Word uses before painting. */
export function wordShapeExtentPx(px: number): number {
	const twipsPerPixel = TWIPS_PER_INCH / PIXELS_PER_INCH;
	return Math.floor(px * twipsPerPixel + 1e-9) / twipsPerPixel;
}
