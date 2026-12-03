import { PIXELS_PER_INCH } from '../units/constants';

/** Calc stores drawing font heights in hundredths of a millimeter and writes PDF millipoints. */
export function calcDrawingFontSize(pixels: number): number {
	const unit = PIXELS_PER_INCH / 2540;
	const height = Math.round(pixels / unit) * unit;
	const millipoints = (72 / PIXELS_PER_INCH) * 1000;
	return Math.round(height * millipoints) / millipoints;
}
