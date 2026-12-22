/**
 * A shape painted with the slide background (`<p:sp useBgFill="1">`, the Fill
 * pane's "Slide background fill"), drawn live.
 *
 * The load pipeline resolves such a shape against its slide's background once
 * (`applyBackgroundFillToShapes` in the core), but a shape switched to it in
 * the inspector has no fill of its own until the deck is reopened, and the
 * fill resolver sees only the element. So the slide stage publishes its
 * resolved background as CSS custom properties ({@link slideBackgroundVariables},
 * merged into `getSlideBackgroundStyle`), and the fill resolver paints a
 * background-filled shape with them ({@link slideBackgroundShapeFill}). The
 * shape inherits the properties from the stage it is drawn in, so every
 * binding draws it without wiring of its own; the paint is offset by the
 * shape's position so the slide background lines up across the shape, as it
 * does in PowerPoint.
 *
 * @module render/slide-background-fill
 */
import type { PptxElement, PptxImageProperties, ShapeStyle } from 'ooxml-core/pptx';

import type { CssStyleMap } from './element-style-transform';
import type { SlideBackgroundSize } from './slide-background';
import {
	hasTileMetadata,
	roundDestinationLength,
	stretchedBackgroundDestination,
	type SlideBackgroundDestination,
} from './slide-background-destination';
import type { SlideBackgroundTile } from './slide-background-tile';

interface BackgroundCropAxis {
	retained: number;
	start: number;
}

export interface StretchedBackgroundCrop {
	horizontal: BackgroundCropAxis;
	vertical: BackgroundCropAxis;
}

function cropAxis(start: number, end: number): BackgroundCropAxis | undefined {
	const retained = 1 - start - end;
	return Math.abs(start) <= 1 && Math.abs(end) <= 1 && retained >= 0.01
		? { retained, start }
		: undefined;
}

export function stretchedBackgroundCrop(
	image: PptxImageProperties | undefined,
	slideSize?: SlideBackgroundSize,
): StretchedBackgroundCrop | undefined {
	if (
		!image ||
		hasTileMetadata(image) ||
		image.fillRectLeft ||
		image.fillRectRight ||
		image.fillRectTop ||
		image.fillRectBottom
	) {
		return undefined;
	}
	const horizontal = cropAxis(image.cropLeft ?? 0, image.cropRight ?? 0);
	const vertical = cropAxis(image.cropTop ?? 0, image.cropBottom ?? 0);
	if (
		!horizontal ||
		!vertical ||
		!canAlignCropAxis(horizontal, slideSize?.widthPx) ||
		!canAlignCropAxis(vertical, slideSize?.heightPx) ||
		(horizontal.start === 0 &&
			vertical.start === 0 &&
			horizontal.retained === 1 &&
			vertical.retained === 1)
	) {
		return undefined;
	}
	return { horizontal, vertical };
}

const isFullSizeCrop = (retained: number): boolean => Math.abs(retained - 1) <= 1e-7;

function canAlignCropAxis(
	{ retained, start }: BackgroundCropAxis,
	length: number | undefined,
): boolean {
	return (
		start === 0 ||
		!isFullSizeCrop(retained) ||
		(length !== undefined && Number.isFinite(length) && length > 0)
	);
}

function alignCropAxis({ retained, start }: BackgroundCropAxis, length?: number): string {
	if (start === 0) return '0%';
	// Equal image and stage dimensions give CSS no space to resolve a percentage against.
	if (length !== undefined && isFullSizeCrop(retained))
		return `${roundDestinationLength((-start * length) / retained)}px`;
	// A cropped start moves outside the frame; an outset leaves an unpainted margin.
	return `${(100 * start) / (1 - retained)}%`;
}

export function stretchedBackgroundStyle(
	{ horizontal, vertical }: StretchedBackgroundCrop,
	slideSize?: SlideBackgroundSize,
): CssStyleMap {
	return {
		'background-size': `${100 / horizontal.retained}% ${100 / vertical.retained}%`,
		'background-position': `${alignCropAxis(horizontal, slideSize?.widthPx)} ${alignCropAxis(vertical, slideSize?.heightPx)}`,
	};
}

/**
 * Maps the cropped source into a stretch frame that contains the entire slide.
 * The slide clips the expanded image, so no additional destination clip is needed.
 */
export function stretchedBackgroundCombinedOutsets(
	image: PptxImageProperties | undefined,
): SlideBackgroundDestination | undefined {
	if (!image || hasTileMetadata(image)) return undefined;
	const { cropLeft = 0, cropRight = 0, cropTop = 0, cropBottom = 0 } = image;
	const { fillRectLeft = 0, fillRectRight = 0, fillRectTop = 0, fillRectBottom = 0 } = image;
	if (
		Math.min(cropLeft, cropRight, cropTop, cropBottom) < 0 ||
		Math.max(cropLeft, cropRight, cropTop, cropBottom) === 0 ||
		Math.max(fillRectLeft, fillRectRight, fillRectTop, fillRectBottom) > 0
	) {
		return undefined;
	}
	const horizontal = cropAxis(cropLeft, cropRight);
	const vertical = cropAxis(cropTop, cropBottom);
	const frame = stretchedBackgroundDestination({
		fillRectLeft,
		fillRectRight,
		fillRectTop,
		fillRectBottom,
	});
	if (!horizontal || !vertical || !frame) return undefined;
	const width = frame.width / horizontal.retained;
	const height = frame.height / vertical.retained;
	// Keep the same maximum picture scale as the source-only renderer.
	if (width > 100 || height > 100) return undefined;
	return {
		left: frame.left - horizontal.start * width,
		top: frame.top - vertical.start * height,
		width,
		height,
	};
}

/** The custom properties a slide stage publishes for background-filled shapes. */
export const SLIDE_BACKGROUND_VARIABLES = {
	color: '--pptx-slide-bg-color',
	image: '--pptx-slide-bg-image',
	size: '--pptx-slide-bg-size',
	repeat: '--pptx-slide-bg-repeat',
	x: '--pptx-slide-bg-x',
	y: '--pptx-slide-bg-y',
} as const;

/**
 * The custom properties for a stage whose resolved `background-*` style is
 * `style`: the same paint, sized to the whole slide when its size is known.
 */
export function slideBackgroundVariables(
	style: CssStyleMap,
	slideSize?: { widthPx: number; heightPx: number },
	crop?: StretchedBackgroundCrop,
	destination?: SlideBackgroundDestination,
	tile?: SlideBackgroundTile,
): CssStyleMap {
	const image = style['background-image'];
	const pattern = style['background-repeat'] === 'repeat';
	const vars: CssStyleMap = {
		[SLIDE_BACKGROUND_VARIABLES.color]: style['background-color'] ?? 'transparent',
		[SLIDE_BACKGROUND_VARIABLES.image]: image ?? 'none',
		[SLIDE_BACKGROUND_VARIABLES.repeat]: pattern ? 'repeat' : 'no-repeat',
		[SLIDE_BACKGROUND_VARIABLES.x]: '0px',
		[SLIDE_BACKGROUND_VARIABLES.y]: '0px',
	};
	if (tile) {
		vars[SLIDE_BACKGROUND_VARIABLES.size] = tile.size;
		vars[SLIDE_BACKGROUND_VARIABLES.x] = `${tile.x}px`;
		vars[SLIDE_BACKGROUND_VARIABLES.y] = `${tile.y}px`;
	} else if (!pattern && slideSize && slideSize.widthPx > 0 && slideSize.heightPx > 0) {
		if (destination) {
			const width = roundDestinationLength(slideSize.widthPx * destination.width);
			const height = roundDestinationLength(slideSize.heightPx * destination.height);
			vars[SLIDE_BACKGROUND_VARIABLES.size] = `${width}px ${height}px`;
			vars[SLIDE_BACKGROUND_VARIABLES.x] =
				`${roundDestinationLength(slideSize.widthPx * destination.left)}px`;
			vars[SLIDE_BACKGROUND_VARIABLES.y] =
				`${roundDestinationLength(slideSize.heightPx * destination.top)}px`;
			return vars;
		}
		const width = slideSize.widthPx / (crop?.horizontal.retained ?? 1);
		const height = slideSize.heightPx / (crop?.vertical.retained ?? 1);
		vars[SLIDE_BACKGROUND_VARIABLES.size] = `${width}px ${height}px`;
		if (crop) {
			vars[SLIDE_BACKGROUND_VARIABLES.x] = `${-crop.horizontal.start * width}px`;
			vars[SLIDE_BACKGROUND_VARIABLES.y] = `${-crop.vertical.start * height}px`;
		}
	} else if (pattern) {
		vars[SLIDE_BACKGROUND_VARIABLES.size] = 'auto';
	}
	return vars;
}

/** The background fill modes that can follow the current stage without losing their fallback. */
export function paintsLiveSlideBackground(style: ShapeStyle | undefined): boolean {
	return (
		style?.useBackgroundFill === true &&
		(style.fillMode === 'solid' ||
			(style.fillMode === 'gradient' && Boolean(style.fillGradient)) ||
			(style.fillMode ?? 'none') === 'none')
	);
}

/**
 * The CSS fill of a background-filled shape: the stage's published slide
 * background, offset by the shape's position on the slide.
 */
export function slideBackgroundShapeFill(
	element: PptxElement,
	{ color = 'transparent', image }: { color?: string; image?: string } = {},
): {
	backgroundColor: string;
	backgroundImage: string;
	backgroundSize: string;
	backgroundRepeat: string;
	backgroundPosition: string;
} {
	const v = SLIDE_BACKGROUND_VARIABLES;
	const x = element.x ?? 0;
	const y = element.y ?? 0;
	// The cached gradient is local to the shape when no stage supplies its origin.
	return {
		backgroundColor: `var(${v.color}, ${color})`,
		backgroundImage: `var(${v.image}, ${image ?? 'none'})`,
		backgroundSize: `var(${v.size}, 100% 100%)`,
		backgroundRepeat: `var(${v.repeat}, no-repeat)`,
		backgroundPosition: `calc(var(${v.x}, ${image ? x : 0}px) - ${x}px) calc(var(${v.y}, ${image ? y : 0}px) - ${y}px)`,
	};
}
