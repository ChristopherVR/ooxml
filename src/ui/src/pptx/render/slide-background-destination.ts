import type { PptxImageProperties } from 'ooxml-core/pptx';

import type { CssStyleMap } from './element-style-transform';
import type { SlideBackgroundSize } from './slide-background';

export interface SlideBackgroundDestination {
	left: number;
	top: number;
	width: number;
	height: number;
}

export function hasTileMetadata(image: PptxImageProperties): boolean {
	return (
		image.tileScaleX !== undefined ||
		image.tileScaleY !== undefined ||
		image.tileOffsetX !== undefined ||
		image.tileOffsetY !== undefined ||
		image.tileAlignment !== undefined ||
		image.tileFlip !== undefined
	);
}

const needsLengthPosition = (offset: number, span: number): boolean =>
	offset !== 0 && Math.abs(1 - span) <= 1e-7;

function destinationSpan(
	leading: number,
	trailing: number,
	length: number | undefined,
): number | undefined {
	const span = 1 - leading - trailing;
	return Math.abs(leading) <= 1 &&
		Math.abs(trailing) <= 1 &&
		span >= 0.01 &&
		(!needsLengthPosition(leading, span) ||
			(length !== undefined && Number.isFinite(length) && length > 0))
		? span
		: undefined;
}

export function stretchedBackgroundDestination(
	image: PptxImageProperties | undefined,
	slideSize?: SlideBackgroundSize,
): SlideBackgroundDestination | undefined {
	if (
		!image ||
		hasTileMetadata(image) ||
		(image.cropLeft ?? 0) !== 0 ||
		(image.cropRight ?? 0) !== 0 ||
		(image.cropTop ?? 0) !== 0 ||
		(image.cropBottom ?? 0) !== 0
	)
		return undefined;
	const left = image.fillRectLeft ?? 0;
	const right = image.fillRectRight ?? 0;
	const top = image.fillRectTop ?? 0;
	const bottom = image.fillRectBottom ?? 0;
	if (left === 0 && right === 0 && top === 0 && bottom === 0) return undefined;
	const width = destinationSpan(left, right, slideSize?.widthPx);
	const height = destinationSpan(top, bottom, slideSize?.heightPx);
	return width && height ? { left, top, width, height } : undefined;
}

/** Whether a picture as large as the slide is moved while the slide's size is not known. */
export function needsSlideSize(
	{ left, top, width, height }: SlideBackgroundDestination,
	slideSize?: SlideBackgroundSize,
): boolean {
	const known = (length?: number) => length !== undefined && Number.isFinite(length) && length > 0;
	return (
		(needsLengthPosition(left, width) && !known(slideSize?.widthPx)) ||
		(needsLengthPosition(top, height) && !known(slideSize?.heightPx))
	);
}

export const roundDestinationLength = (value: number): number => Number(value.toFixed(6));
const percent = (fraction: number) => `${roundDestinationLength(fraction * 100)}%`;
function position(offset: number, span: number, length: number | undefined): string {
	if (offset === 0) return '0%';
	// An equal-size image has no remaining space to resolve a CSS percentage against.
	if (length !== undefined && needsLengthPosition(offset, span))
		return `${roundDestinationLength(offset * length)}px`;
	return percent(offset / (1 - span));
}

export function stretchedDestinationStyle(
	{ left, top, width, height }: SlideBackgroundDestination,
	slideSize?: SlideBackgroundSize,
): CssStyleMap {
	return {
		'background-size': `${percent(width)} ${percent(height)}`,
		'background-position': `${position(left, width, slideSize?.widthPx)} ${position(top, height, slideSize?.heightPx)}`,
	};
}
