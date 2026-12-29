import { decodeBase64 } from '../../digest/base64';
import { naturalSizeAtDensity, readPictureDensity } from '../../drawingml/picture-density';
import { inspectBmp } from '../../drawingml/bmp-inspection';
import { inspectRasterImage, RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { isTiledPicture, pictureTileGeometry } from '../../geometry/picture-tile';
import { parseDataUrlHeader } from '../../opc/safe-resource-url';
import { EMU_PER_PIXEL } from '../../units/constants';
import type { PptxImageProperties } from '../core/types/image';
import { wrapSvgImageCrop } from './svg-image-crop';
import { svgAttributes as attrs } from './svg-xml';

type Frame = PptxImageProperties & { width: number; height: number };

/** The size at 96 pixels to the inch of a picture that repeats, or `undefined` for one that cannot. */
export type SvgTileSize = (
	href: string,
	tile: PptxImageProperties,
) => { width: number; height: number } | undefined;

function embeddedRasterSize(href: string): { width: number; height: number } | undefined {
	const header = parseDataUrlHeader(href);
	if (!header?.base64 || !/^image\/(?:png|jpe?g|gif|bmp)$/u.test(header.mime)) return undefined;
	const payloadStart = href.indexOf(',') + 1;
	if (href.length - payloadStart > Math.ceil(RASTER_IMAGE_LIMITS.maxImageBytes / 3) * 4)
		return undefined;

	try {
		const bytes = decodeBase64(href.slice(payloadStart));
		if (!bytes || bytes.byteLength > RASTER_IMAGE_LIMITS.maxImageBytes) return undefined;
		if (header.mime === 'image/bmp') {
			if (bytes[0] !== 0x42 || bytes[1] !== 0x4d) return undefined;
			const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
			const [width, height] = inspectBmp(view, RASTER_IMAGE_LIMITS);
			return naturalSizeAtDensity({ width, height }, readPictureDensity(bytes));
		}
		const { pixelWidth, pixelHeight } = inspectRasterImage(bytes);
		const pixels = { width: pixelWidth, height: pixelHeight };
		return naturalSizeAtDensity(pixels, readPictureDensity(bytes));
	} catch {
		return undefined;
	}
}

/** Repeat one or four cells, not one image per visible repeat. */
export function svgBackgroundTilePattern(
	id: string,
	frame: Frame,
	href: string,
	renderImage: (width: number, height: number, stretch: boolean) => string,
	/** Default: from the picture's own header. */
	sizeOf: SvgTileSize = embeddedRasterSize,
): string | undefined {
	if (!isTiledPicture(frame)) return undefined;
	const raster = sizeOf(href, frame);
	const cell =
		raster &&
		pictureTileGeometry(frame, raster, {
			scaleX: frame.tileScaleX,
			scaleY: frame.tileScaleY,
			offsetXEmu: (frame.tileOffsetX ?? 0) * EMU_PER_PIXEL,
			offsetYEmu: (frame.tileOffsetY ?? 0) * EMU_PER_PIXEL,
			alignment: frame.tileAlignment,
			flip: frame.tileFlip,
		});
	if (!cell || ![cell.x, cell.y, cell.width * 2, cell.height * 2].every(Number.isFinite))
		return undefined;
	const { width, height, x, y, columns, rows } = cell;
	const imageId = `${id}_image`;
	const image = wrapSvgImageCrop({ ...frame, width, height }, () =>
		renderImage(width, height, true),
	);
	const copy = (transform?: string) => `<use${attrs({ href: `#${imageId}`, transform })} />`;
	const copies = [copy()];
	if (columns === 2) copies.push(copy(`translate(${width * 2} 0) scale(-1 1)`));
	if (rows === 2) copies.push(copy(`translate(0 ${height * 2}) scale(1 -1)`));
	if (columns === 2 && rows === 2)
		copies.push(copy(`translate(${width * 2} ${height * 2}) scale(-1 -1)`));
	const patternAttrs = attrs({
		id,
		x,
		y,
		width: width * columns,
		height: height * rows,
		patternUnits: 'userSpaceOnUse',
	});
	return `<g${attrs({ id: imageId })}>${image}</g><pattern${patternAttrs}>${copies.join('')}</pattern>`;
}
