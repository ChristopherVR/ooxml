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
import {
	hasTileMetadata,
	roundDestinationLength,
	type SlideBackgroundDestination,
} from './slide-background-destination';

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
	return Number.isFinite(retained) && start >= 0 && end >= 0 && retained >= 0.01
		? { retained, start }
		: undefined;
}

export function stretchedBackgroundCrop(
	image: PptxImageProperties | undefined,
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
	if (!horizontal || !vertical || (horizontal.retained === 1 && vertical.retained === 1)) {
		return undefined;
	}
	return { horizontal, vertical };
}

function alignCropAxis({ retained, start }: BackgroundCropAxis): string {
	// CSS aligns a percentage of the image with the same percentage of the
	// slide. With a larger image, this shifts its cropped-away start outside.
	return start === 0 ? '0%' : `${(100 * start) / (1 - retained)}%`;
}

export function stretchedBackgroundStyle({
	horizontal,
	vertical,
}: StretchedBackgroundCrop): CssStyleMap {
	return {
		'background-size': `${100 / horizontal.retained}% ${100 / vertical.retained}%`,
		'background-position': `${alignCropAxis(horizontal)} ${alignCropAxis(vertical)}`,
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
	if (!pattern && slideSize && slideSize.widthPx > 0 && slideSize.heightPx > 0) {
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

/** Whether `style` paints the slide background but carries no resolved copy of it. */
export function paintsLiveSlideBackground(style: ShapeStyle | undefined): boolean {
	return style?.useBackgroundFill === true && (style.fillMode ?? 'none') === 'none';
}

/**
 * The CSS fill of a background-filled shape: the stage's published slide
 * background, offset by the shape's position on the slide.
 */
export function slideBackgroundShapeFill(element: PptxElement): {
	backgroundColor: string;
	backgroundImage: string;
	backgroundSize: string;
	backgroundRepeat: string;
	backgroundPosition: string;
} {
	const v = SLIDE_BACKGROUND_VARIABLES;
	return {
		backgroundColor: `var(${v.color}, transparent)`,
		backgroundImage: `var(${v.image}, none)`,
		backgroundSize: `var(${v.size}, 100% 100%)`,
		backgroundRepeat: `var(${v.repeat}, no-repeat)`,
		backgroundPosition: `calc(var(${v.x}, 0px) - ${element.x ?? 0}px) calc(var(${v.y}, 0px) - ${element.y ?? 0}px)`,
	};
}
