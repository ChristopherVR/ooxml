import { wordShapeExtentPx } from '../drawing-units';
import { placeInFrames, type FloatFrames, type FloatPlacement } from './floats';
import type { LayoutFloat } from './input';
import { floatExclusion, lineBoxesFor, wrapsText } from './wrap';

export interface AnchoredFloat {
	float: LayoutFloat;
	index: number;
	frames: FloatFrames;
	position: FloatPlacement;
}

/** The text track beside the paragraph's own wrapping objects, before applying paragraph indents. */
export function trackBesideWrappingSiblings(
	floats: readonly AnchoredFloat[],
	lineTopPx: number,
	lineHeightPx: number,
): { leftInsetPx: number; rightInsetPx: number; topPx: number } | undefined {
	const column = floats[0]?.frames.column;
	if (!column || !floats.some(({ float }) => !wrapsText(float))) return;
	const exclusions = floats.flatMap(({ float, position }) => {
		if (!wrapsText(float)) return [];
		const { widthPx, heightPx } = float;
		// This legacy rule keeps only the effect extent above and below (not distT/distB).
		const box = floatExclusion(
			{
				...float,
				...position,
				widthPx: float.chart?.shape ? wordShapeExtentPx(widthPx) : widthPx,
				heightPx: float.chart?.shape ? wordShapeExtentPx(heightPx) : heightPx,
			},
			undefined,
			{ vertical: false },
		);
		if (!box.contour) {
			const top = float.effectExtentPx?.top ?? 0;
			box.yPx -= top;
			box.heightPx += top + (float.effectExtentPx?.bottom ?? 0);
		}
		return [box];
	});
	if (!exclusions.length) return;
	const lineBox = lineBoxesFor(exclusions, lineTopPx, column.start, column.size);
	let gap = 0;
	let box = lineBox(0, lineHeightPx);
	for (let step = 0; box.gapBeforePx > 1e-6 && step < exclusions.length; step++) {
		gap += box.gapBeforePx;
		box = lineBox(gap, lineHeightPx);
	}
	if (box.gapBeforePx > 1e-6 || box.leftInsetPx <= 0) return;
	return { leftInsetPx: box.leftInsetPx, rightInsetPx: box.rightInsetPx, topPx: lineTopPx + gap };
}

/** Word uses the displaced line's track for column and character frames in legacy mode. */
export function placeNonWrappingSibling(
	{ float, frames, position }: AnchoredFloat,
	track: NonNullable<ReturnType<typeof trackBesideWrappingSiblings>>,
): ReturnType<typeof placeInFrames> {
	if (wrapsText(float)) return position;
	const left = frames.column.start + track.leftInsetPx;
	return placeInFrames(float, {
		...frames,
		column: { start: left, size: frames.column.size - track.leftInsetPx - track.rightInsetPx },
		characterPx: Math.max(left, frames.characterPx ?? left),
		paragraph: { ...frames.paragraph, start: track.topPx },
		line: { start: track.topPx, size: frames.line?.size ?? frames.paragraph.size },
	});
}
