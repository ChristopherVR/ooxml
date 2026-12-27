import type { VisioImage } from './model';
import { number, type Report, type Sheet } from './sheet';

/**
 * The Image Properties cells of a picture, those that are not neutral. Visio ignores a fraction
 * outside 0 to 1, but holds Gamma to its lowest value. It adjusts bitmaps only: a metafile keeps its
 * colours and is never transparent (`metafile-adjustments-native.md`).
 */
export function adjustedPicture(image: VisioImage, sheet: Sheet, report: Report): VisioImage {
	if (image.sourceMimeType === 'image/x-emf') return { ...image, opacity: 1 };
	const fraction = (name: string, neutral = 0) => {
		const value = number(sheet.cells, name, neutral, report);
		return value >= 0 && value <= 1 ? value : neutral;
	};
	const brightness = fraction('Brightness', 0.5);
	const contrast = fraction('Contrast', 0.5);
	const gamma = Math.max(1 / 32, Math.min(1000, number(sheet.cells, 'Gamma', 1, report)));
	image.opacity = 1 - fraction('Transparency');
	if (brightness !== 0.5) image.brightness = brightness;
	if (contrast !== 0.5) image.contrast = contrast;
	if (gamma !== 1) image.gamma = gamma;
	for (const name of ['blur', 'sharpen', 'denoise'] as const) {
		const amount = fraction(name[0]!.toUpperCase() + name.slice(1));
		if (amount) image[name] = amount;
	}
	return image;
}
