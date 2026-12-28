import type { AffineMatrix } from '../geometry/affine';
import { spend, type PatternBudget } from './custom-pattern-budget';
import type { VisioImage, VisioPatternPaint, VisioShape } from './model';

/** The lowest picture of a pattern master, in the size it has there. */
export interface PatternPicture {
	image: VisioImage;
	width: number;
	height: number;
}

/** A picture a pattern can hold: one with pixels, whose artwork is not that of a metafile. */
export function patternPicture({ image, width, height }: VisioShape): PatternPicture | undefined {
	if (!image || image.mimeType === 'image/svg+xml') return undefined;
	const { mimeType, bytes, pixelWidth, pixelHeight, brightness, contrast, gamma } = image;
	const [w, h] = [image.width ?? width, image.height ?? height];
	if (!(w > 0 && h > 0)) return undefined;
	return {
		width: w,
		height: h,
		image: {
			mimeType,
			bytes,
			pixelWidth,
			pixelHeight,
			...(brightness !== undefined && { brightness }),
			...(contrast !== undefined && { contrast }),
			...(gamma !== undefined && { gamma }),
		},
	};
}

const text = (value: number) => String(Math.round(value * 1e5) / 1e5 || 0);

/**
 * A picture of a pattern as the paint of a rectangle: from `place` on it fills `width` by `height`, and
 * repeats beyond. `seam` widens the rectangle, so that no gap shows between two that touch.
 */
export function picturePaint(
	{ image }: PatternPicture,
	place: AffineMatrix,
	[width, height]: readonly [number, number],
	budget: PatternBudget,
	[columns, rows]: readonly [number, number] = [1, 1],
	seam = 0,
): VisioPatternPaint {
	spend(budget, 'nodes', 5);
	const [a, b, c, d, e, f] = place;
	const corner = (x: number, y: number) => `${text(a * x + c * y + e)} ${text(b * x + d * y + f)}`;
	const [left, right, top] = [-seam, width * columns + seam, height * rows + seam];
	return {
		path: `M${corner(left, left)}L${corner(right, left)}L${corner(right, top)}L${corner(left, top)}Z`,
		style: {
			fill: '#ffffff',
			// Visio leaves the transparency of the picture out here, but not that of its pixels.
			fillOpacity: 1,
			fillPattern: { ...image, width, height, place },
			lineColor: '#000000',
			lineOpacity: 1,
			lineWidth: 0,
			linePattern: 0,
			startArrow: 0,
			endArrow: 0,
		},
	};
}
