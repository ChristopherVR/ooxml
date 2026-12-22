import { svgBackgroundTilePattern } from './svg-background-tile';
import { wrapSvgBackgroundImage } from './svg-image-crop';
import { svgAttributes as attrs } from './svg-xml';
import type { ShapeStyle } from '../core/types/shape-style';

interface PictureFillOptions {
	width: number;
	height: number;
	style: ShapeStyle;
	/** The outline the picture is cut to, as path data. */
	outline: string;
	id: string;
	define: (markup: string) => void;
}

/**
 * A shape's picture fill as a picture clipped to the shape, stretched into its fill rectangle or
 * tiled. `undefined` when the shape has no picture of its own to draw.
 */
export function svgPictureFill(options: PictureFillOptions): string | undefined {
	const { width, height, style, outline, id, define } = options;
	const url = style.fillMode === 'image' ? style.fillImageUrl : undefined;
	// Only a picture the file carries: a package path or a web address is not one.
	if (!url || !/^(?:data:image\/|blob:)/iu.test(url) || !(width > 0 && height > 0))
		return undefined;
	const image = (imageWidth: number, imageHeight: number) =>
		`<image${attrs({
			width: imageWidth,
			height: imageHeight,
			preserveAspectRatio: 'none',
			href: url,
		})} />`;
	const tiled = style.fillImageMode === 'tile';
	const { tileScaleX, tileScaleY, ...stretch } = style.fillImageLayout ?? {};
	const layout = tiled
		? { ...stretch, tileScaleX: tileScaleX ?? 1, tileScaleY: tileScaleY ?? 1 }
		: stretch;
	const frame = { ...layout, width, height };
	const pattern = tiled && svgBackgroundTilePattern(`${id}_tile`, frame, url, image);
	if (pattern) define(pattern);
	define(`<clipPath id="${id}"><path${attrs({ d: outline, 'clip-rule': 'evenodd' })} /></clipPath>`);
	const picture = pattern
		? `<rect${attrs({ width, height, fill: `url(#${id}_tile)` })} />`
		: wrapSvgBackgroundImage({ ...stretch, width, height }, image);
	return `<g${attrs({ 'clip-path': `url(#${id})`, opacity: style.fillOpacity })}>${picture}</g>`;
}
