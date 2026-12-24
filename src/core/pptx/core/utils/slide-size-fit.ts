/** Which axis decides the one factor content is scaled by when the slide changes its shape. */
export type SlideSizeFitMode = 'maximize' | 'ensureFit';

/** Scale by one factor and centre: `(scale, offsetX, offsetY)`, the offsets in the sizes' unit. */
export interface SlideSizeFit {
	readonly scale: number;
	readonly offsetX: number;
	readonly offsetY: number;
}

/**
 * How content of a slide of one size is placed on a slide of another: scaled by the larger
 * (`maximize`) or the smaller (`ensureFit`) of the two axis ratios, then centred.
 */
export function fitSlideSize(
	from: { readonly width: number; readonly height: number },
	to: { readonly width: number; readonly height: number },
	mode: SlideSizeFitMode,
): SlideSizeFit {
	if (from.width <= 0 || from.height <= 0) return { scale: 1, offsetX: 0, offsetY: 0 };
	const ratioX = to.width / from.width;
	const ratioY = to.height / from.height;
	const scale = mode === 'maximize' ? Math.max(ratioX, ratioY) : Math.min(ratioX, ratioY);
	return {
		scale,
		offsetX: (to.width - from.width * scale) / 2,
		offsetY: (to.height - from.height * scale) / 2,
	};
}
