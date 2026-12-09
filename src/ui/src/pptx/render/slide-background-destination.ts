import type { PptxImageProperties } from 'ooxml-core/pptx';

import type { CssStyleMap } from './element-style-transform';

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

function destinationSpan(leading: number, trailing: number): number | undefined {
	const span = 1 - leading - trailing;
	// A full-size image offset within its frame needs length positioning, not percentages.
	return Math.abs(leading) <= 1 &&
		Math.abs(trailing) <= 1 &&
		span >= 0.01 &&
		(leading === 0 || Math.abs(1 - span) > 1e-7)
		? span
		: undefined;
}

export function stretchedBackgroundDestination(
	image: PptxImageProperties | undefined,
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
	const width = destinationSpan(left, right);
	const height = destinationSpan(top, bottom);
	return width && height ? { left, top, width, height } : undefined;
}

export const roundDestinationLength = (value: number): number => Number(value.toFixed(6));
const percent = (fraction: number) => `${roundDestinationLength(fraction * 100)}%`;
const position = (offset: number, span: number) =>
	offset === 0 ? '0%' : percent(offset / (1 - span));

export function stretchedDestinationStyle({
	left,
	top,
	width,
	height,
}: SlideBackgroundDestination): CssStyleMap {
	return {
		'background-size': `${percent(width)} ${percent(height)}`,
		'background-position': `${position(left, width)} ${position(top, height)}`,
	};
}
