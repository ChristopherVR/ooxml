/**
 * A stretched slide background that both crops (or pads) its source and moves its destination
 * (`a:srcRect` with `a:stretch/a:fillRect`), in the cases that are neither a plain crop nor a plain
 * destination. PowerPoint maps the source rectangle onto the destination and paints nothing
 * outside it, so the parts of the picture that were cropped away are covered with the slide colour
 * where the destination leaves the slide uncovered.
 *
 * @module render/slide-background-combined
 */
import type { PptxImageProperties } from 'ooxml-core/pptx';

import { hasTileMetadata, roundDestinationLength } from './slide-background-destination';
import type { SlideBackgroundDestination } from './slide-background-destination';

export interface CombinedBackgroundStretch extends SlideBackgroundDestination {
	/** What of the whole picture, from each edge, must not show: fractions of the picture. */
	covered: { left: number; top: number; right: number; bottom: number };
}

/** The widest a picture is drawn, in slides, as for a plain source crop. */
const MAX_SPAN = 100;

function axis(cropStart: number, cropEnd: number, fillStart: number, fillEnd: number) {
	const insets = [cropStart, cropEnd, fillStart, fillEnd];
	const shown = 1 - cropStart - cropEnd;
	const destination = 1 - fillStart - fillEnd;
	const span = destination / shown;
	if (
		!insets.every((inset) => Math.abs(inset) <= 1) ||
		shown < 0.01 ||
		destination < 0.01 ||
		span > MAX_SPAN
	)
		return undefined;
	return {
		start: fillStart - cropStart * span,
		span,
		// Beyond an edge of the slide the slide itself clips the picture.
		covered: [
			fillStart > 0 && cropStart > 0 ? cropStart : 0,
			fillEnd > 0 && cropEnd > 0 ? cropEnd : 0,
		] as const,
	};
}

/** Where the whole picture lies, or `undefined` for a picture this case does not describe. */
export function combinedBackgroundStretch(
	image: PptxImageProperties | undefined,
): CombinedBackgroundStretch | undefined {
	if (!image || hasTileMetadata(image)) return undefined;
	const { cropLeft = 0, cropRight = 0, cropTop = 0, cropBottom = 0 } = image;
	const { fillRectLeft = 0, fillRectRight = 0, fillRectTop = 0, fillRectBottom = 0 } = image;
	if (
		[cropLeft, cropRight, cropTop, cropBottom].every((inset) => inset === 0) ||
		[fillRectLeft, fillRectRight, fillRectTop, fillRectBottom].every((inset) => inset === 0)
	)
		return undefined;
	const across = axis(cropLeft, cropRight, fillRectLeft, fillRectRight);
	const down = axis(cropTop, cropBottom, fillRectTop, fillRectBottom);
	return (
		across &&
		down && {
			left: across.start,
			top: down.start,
			width: across.span,
			height: down.span,
			covered: {
				left: across.covered[0],
				right: across.covered[1],
				top: down.covered[0],
				bottom: down.covered[1],
			},
		}
	);
}

function cover(direction: string, start: number, end: number, color: string): string[] {
	if (!start && !end) return [];
	const [from, to] = [start, 1 - end].map((stop) => `${roundDestinationLength(stop * 100)}%`);
	return [
		`linear-gradient(${direction}, ${color} ${from}, transparent ${from}, transparent ${to}, ${color} ${to})`,
	];
}

/**
 * The picture under the layers that cover its cropped edges. They are measured on the picture, so
 * one `background-size` and `background-position` serve every layer.
 */
export function coverCroppedEdges(
	{ covered }: CombinedBackgroundStretch,
	picture: string,
	color: string,
): string {
	return [
		...cover('to right', covered.left, covered.right, color),
		...cover('to bottom', covered.top, covered.bottom, color),
		picture,
	].join(', ');
}
