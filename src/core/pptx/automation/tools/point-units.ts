import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../../units/index';

/** Points, as Office shows lengths, to the deck model's 96 DPI pixels. */
export const pointsToPixels = (points: number): number => (points * EMU_PER_POINT) / EMU_PER_PIXEL;

/** Model pixels to points, by way of whole EMU so a stored length reads back as it was set. */
export const pixelsToPoints = (pixels: number): number =>
	Math.round(pixels * EMU_PER_PIXEL) / EMU_PER_POINT;
