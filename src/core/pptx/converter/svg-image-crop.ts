import type { PptxImageProperties } from '../core/types/image';
import { svgAttributes as attrs } from './svg-xml';

interface ImageCropFrame extends PptxImageProperties {
	width: number;
	height: number;
}

/** The signed source viewport in the image frame's own units, if there is a valid crop. */
export function pictureSourceViewport(
	frame: ImageCropFrame,
): { x: number; y: number; width: number; height: number } | undefined {
	const { width, height, cropLeft = 0, cropTop = 0, cropRight = 0, cropBottom = 0 } = frame;
	if (cropLeft === 0 && cropTop === 0 && cropRight === 0 && cropBottom === 0) return undefined;
	const x = width * cropLeft;
	const y = height * cropTop;
	const visibleWidth = width * (1 - cropLeft - cropRight);
	const visibleHeight = height * (1 - cropTop - cropBottom);
	if (
		![width, height, x, y, visibleWidth, visibleHeight].every(Number.isFinite) ||
		width <= 0 ||
		height <= 0 ||
		visibleWidth <= 0 ||
		visibleHeight <= 0
	)
		return undefined;
	return { x, y, width: visibleWidth, height: visibleHeight };
}

/** Map the source crop into a clipped viewport without changing the picture's frame. */
export function wrapSvgImageCrop(
	frame: ImageCropFrame,
	renderImage: (cropped: boolean) => string,
): string {
	const viewport = pictureSourceViewport(frame);
	if (!viewport) return renderImage(false);
	// Signed insets also represent padding, so do not clamp them to [0, 1].
	const attributes = attrs({
		width: frame.width,
		height: frame.height,
		viewBox: `${viewport.x} ${viewport.y} ${viewport.width} ${viewport.height}`,
		preserveAspectRatio: 'none',
		overflow: 'hidden',
	});
	return `<svg${attributes}>${renderImage(true)}</svg>`;
}

/** Stretch the selected source rectangle into the signed destination bounds on a slide. */
export function wrapSvgBackgroundImage(
	frame: ImageCropFrame,
	renderImage: (width: number, height: number, stretch: boolean) => string,
): string {
	const {
		width,
		height,
		tileScaleX,
		tileScaleY,
		fillRectLeft = 0,
		fillRectTop = 0,
		fillRectRight = 0,
		fillRectBottom = 0,
	} = frame;
	const fallback = () => renderImage(width, height, false);
	if (tileScaleX !== undefined || tileScaleY !== undefined) return fallback();
	if ([fillRectLeft, fillRectTop, fillRectRight, fillRectBottom].every((edge) => edge === 0)) {
		const explicitStretch = [
			frame.fillRectLeft,
			frame.fillRectTop,
			frame.fillRectRight,
			frame.fillRectBottom,
		].some((edge) => edge !== undefined);
		return wrapSvgImageCrop(frame, (cropped) =>
			renderImage(width, height, cropped || explicitStretch),
		);
	}

	const x = width * fillRectLeft;
	const y = height * fillRectTop;
	const destWidth = width * (1 - fillRectLeft - fillRectRight);
	const destHeight = height * (1 - fillRectTop - fillRectBottom);
	if (![x, y, destWidth, destHeight].every(Number.isFinite) || destWidth <= 0 || destHeight <= 0) {
		return fallback();
	}

	const image = wrapSvgImageCrop({ ...frame, width: destWidth, height: destHeight }, () =>
		renderImage(destWidth, destHeight, true),
	);
	const viewportAttrs = attrs({ width, height, overflow: 'hidden' });
	const groupAttrs = attrs({ transform: `translate(${x} ${y})` });
	return `<svg${viewportAttrs}><g${groupAttrs}>${image}</g></svg>`;
}
