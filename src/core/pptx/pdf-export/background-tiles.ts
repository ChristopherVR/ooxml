import { naturalSizeAtDensity, pictureUrlDensity } from '../../drawingml/picture-density';
import { isTiledPicture, pictureTileAlignment } from '../../geometry/picture-tile';
import { IDENTITY, pdfDataPictureResource, type PdfImageResource } from '../../pdf/write';
import type { ImageItem } from '../../pdf/write/pdf-scene-model';
import { pictureSourceViewport } from '../converter/svg-image-crop';
import { splitImageEffectsOpacity } from '../converter/svg-image-effects';
import type { PptxSlide } from '../core/types';

const MAX_BACKGROUND_TILES = 4096;

/** Build the repeats in slide pixels. The page writer clips them to the slide box. */
export function backgroundTiles(
	slide: PptxSlide,
	width: number,
	height: number,
	images: ReadonlyMap<string, PdfImageResource>,
	onApproximation: () => void,
): ImageItem[] | undefined {
	const href = slide.backgroundImage;
	const props = slide.backgroundImageProperties;
	if (!href || !props || !isTiledPicture(props)) return undefined;
	const image = images.get(href) ?? pdfDataPictureResource(href);
	if (!image) return undefined;
	const natural = naturalSizeAtDensity(image, pictureUrlDensity(href));
	const tileWidth = natural.width * (props.tileScaleX ?? 1);
	const tileHeight = natural.height * (props.tileScaleY ?? 1);
	const anchor = pictureTileAlignment(props.tileAlignment);
	const originX = (width - tileWidth) * anchor.x + (props.tileOffsetX ?? 0);
	const originY = (height - tileHeight) * anchor.y + (props.tileOffsetY ?? 0);
	const firstCol = Math.floor(-originX / tileWidth);
	const firstRow = Math.floor(-originY / tileHeight);
	const endCol = Math.ceil((width - originX) / tileWidth);
	const endRow = Math.ceil((height - originY) / tileHeight);
	if (
		!(tileWidth > 0 && tileHeight > 0) ||
		![firstCol, firstRow, endCol, endRow].every(Number.isSafeInteger) ||
		(endCol - firstCol) * (endRow - firstRow) > MAX_BACKGROUND_TILES
	) {
		onApproximation();
		return undefined;
	}
	const alpha = splitImageEffectsOpacity(props.imageEffects).opacity ?? 1;
	const flipX = props.tileFlip === 'x' || props.tileFlip === 'xy';
	const flipY = props.tileFlip === 'y' || props.tileFlip === 'xy';
	const crop = pictureSourceViewport({ ...props, width: tileWidth, height: tileHeight });
	const scaleX = crop ? tileWidth / crop.width : 1;
	const scaleY = crop ? tileHeight / crop.height : 1;
	const imageWidth = tileWidth * scaleX;
	const imageHeight = tileHeight * scaleY;
	const shiftX = crop ? -crop.x * scaleX : 0;
	const shiftY = crop ? -crop.y * scaleY : 0;
	const clipCrop = crop && [imageWidth, imageHeight, shiftX, shiftY].every(Number.isFinite);
	const tiles: ImageItem[] = [];
	for (let row = firstRow; row < endRow; row++) {
		for (let col = firstCol; col < endCol; col++) {
			const x = originX + col * tileWidth;
			const y = originY + row * tileHeight;
			const mirrorX = flipX && col % 2 !== 0;
			const mirrorY = flipY && row % 2 !== 0;
			tiles.push({
				kind: 'image',
				matrix:
					mirrorX || mirrorY
						? [
								mirrorX ? -1 : 1,
								0,
								0,
								mirrorY ? -1 : 1,
								mirrorX ? 2 * x + tileWidth : 0,
								mirrorY ? 2 * y + tileHeight : 0,
							]
						: IDENTITY,
				clips: clipCrop
					? [
							{
								matrix: IDENTITY,
								d: `M ${x} ${y} L ${x + tileWidth} ${y} L ${x + tileWidth} ${y + tileHeight} L ${x} ${y + tileHeight} Z`,
							},
						]
					: [],
				alpha,
				x: clipCrop ? x + shiftX : x,
				y: clipCrop ? y + shiftY : y,
				width: clipCrop ? imageWidth : tileWidth,
				height: clipCrop ? imageHeight : tileHeight,
				image,
			});
		}
	}
	return tiles;
}
