/**
 * A slide background picture that repeats (`a:blipFill/a:tile`).
 *
 * A tile is a share of the picture's own size (ECMA-376 20.1.8.58), which CSS cannot name for a
 * background. The size is taken from the probe cache when the picture has been measured. Until
 * then a tile at 100% repeats at its natural size, and an evenly scaled one as an image of another
 * density, neither of which needs the number.
 *
 * @module render/slide-background-tile
 */
import { pictureTileAlignment } from 'ooxml-core/geometry';
import { cssPictureUrl } from 'ooxml-core/opc';
import type { PptxImageProperties } from 'ooxml-core/pptx';

import type { CssStyleMap } from './element-style-transform';
import { getCachedNativeImageSize, probeNativeImageSize } from './image-native-size';
import { getPictureTileCss, statesPictureDensity } from './image-tiling';
import type { SlideBackgroundSize } from './slide-background';
import { hasTileMetadata, roundDestinationLength } from './slide-background-destination';

export interface SlideBackgroundTile {
	/** The `background-image` layer of one tile. */
	picture: string;
	style: CssStyleMap;
	/** `background-size` and the grid origin on the slide, for shapes that show the background. */
	size: string;
	x: number;
	y: number;
}

const usable = (scale: number) => Number.isFinite(scale) && scale > 0;

export function slideBackgroundTile(
	image: PptxImageProperties | undefined,
	url: string,
	slideSize?: SlideBackgroundSize,
): SlideBackgroundTile | undefined {
	if (!image || !hasTileMetadata(image)) return undefined;
	const address = cssPictureUrl(url);
	if (!address) return undefined;
	const { tileScaleX = 1, tileScaleY = 1, tileOffsetX = 0, tileOffsetY = 0 } = image;
	if (!usable(tileScaleX) || !usable(tileScaleY)) return undefined;
	const native = getCachedNativeImageSize(url);
	const mirrored = image.tileFlip !== undefined && image.tileFlip !== 'none';
	// Only these need the number; it serves the next drawing of the slide.
	if (!native && (mirrored || tileScaleX !== tileScaleY || statesPictureDensity(url))) {
		void probeNativeImageSize(url);
	}
	const css = getPictureTileCss(native ? image : { ...image, tileFlip: 'none' }, url, native);
	const size = native ? String(css.backgroundSize) : 'auto';
	const picture =
		native || tileScaleX === 1 || statesPictureDensity(url)
			? String(css.backgroundImage)
			: `image-set(${address} ${roundDestinationLength(1 / tileScaleX)}x)`;
	const anchor = pictureTileAlignment(image.tileAlignment);
	const origin = (share: number, slide = 0, tile = 0) =>
		tile > 0 && slide > 0 ? roundDestinationLength(share * (slide - tile)) : 0;
	const [width, height] = native ? size.split(' ').map(Number.parseFloat) : [];
	return {
		picture,
		style: {
			'background-size': size,
			'background-position': css.backgroundPosition ?? '0% 0%',
			'background-repeat': 'repeat',
		},
		size,
		x: origin(anchor.x, slideSize?.widthPx, width) + tileOffsetX,
		y: origin(anchor.y, slideSize?.heightPx, height) + tileOffsetY,
	};
}
